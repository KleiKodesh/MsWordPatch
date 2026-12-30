using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Automation;
using Microsoft.Win32;

namespace TitleBarCheck
{
    /// <summary>TitleBarCheck &lt;out folder&gt; [main,themes,live,rtl,scale]: exit 0 all passed, 1 failures, 2 cannot run here.</summary>
    static partial class Program
    {
        const string OurId = "KleiKodesh", StockId = "TitleBarTest.StockPane", View = "RegexFind", OtherView = "Torah Design", OtherViewId = "DocDesign";
        const string OfficeCommon = @"Software\Microsoft\Office\16.0\Common";

        static Word _w;
        static bool _rtl;

        [MTAThread]
        static int Main(string[] args)
        {
            if (Environment.GetEnvironmentVariable("GITHUB_ACTIONS") != "true") { Console.WriteLine("only on a GitHub runner: it takes the mouse, Word and the screen's settings"); return 2; }
            Report.Folder = Path.GetFullPath(args[0]); Directory.CreateDirectory(Report.Folder);
            var parts = (args.Length > 1 && args[1] != "" ? args[1] : "main,macros,themes,live,rtl,scale").Split(',');
            // Never a job that hangs until GitHub's limit: what is known by then is reported.
            var guard = new Timer(_ => { Report.Check("time limit", false, "stopped after 28 minutes"); Report.Shot("time-limit"); Environment.Exit(1); }, null, TimeSpan.FromMinutes(28), Timeout.InfiniteTimeSpan);
            var began = DateTime.Now;

            Report.Begin("setup");
            Report.Note("Windows " + Registry.GetValue(@"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion", "ProductName", "") + " build " + Registry.GetValue(@"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion", "CurrentBuild", ""));
            Report.Note("screen sizes offered: " + string.Join(" ", Win.Resolutions().Select(s => s.Width + "x" + s.Height)));
            Report.Note("screen " + Win.SetResolution(1920, 1080));
            Report.Note("scalings offered at this size: " + string.Join(" ", Win.AllowedScales(out var why)) + " " + why);
            Report.Note("Office theme value before the first start: " + (Registry.CurrentUser.OpenSubKey(OfficeCommon)?.GetValue("UI Theme") ?? "none"));
            foreach (var h in Win.AllTops())                        // the runner's own console and what a fresh Windows opens
            {
                string c = Win.Class(h); var r = Win.Rect(h);
                if (r.Width < 50 || r.Height < 50 || c == "Progman" || c == "WorkerW" || c == "Shell_TrayWnd") continue;
                Report.Note("put away: " + Win.Describe(h)); Win.ShowWindow(h, 7);
            }

            Registry.SetValue(@"HKEY_CURRENT_USER\Software\VB and VBA Program Settings\KleiKodesh\Ribbon", "DefaultButton", View);   // the user's own setting "Main button"
            Registry.SetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Office\16.0\Word\Security", "AccessVBOM", 1);                    // for the macro check
            // A fresh Word asks its first-start questions late, over whatever is being done: a start of its own takes them.
            InWord("first start", () =>
            {
                for (int i = 0; i < 20; i++) { Thread.Sleep(1000); _w.Dismiss(); }
                // The very first pane on a fresh machine is slow (19 s seen, 0.15 s the next time): waited for here, and told.
                Step("first pane", () => { var t = Stopwatch.StartNew(); Open(); int n = Bars(1, default, 90000).Count; Report.Check("the first pane opens", n == 1, n + " bars after " + t.ElapsedMilliseconds + " ms"); });
            });
            foreach (var part in parts)
                switch (part.Trim())
                {
                    case "main": Everyday(); break;
                    case "proof": Proof.Run(); break;
                    case "click": Proof.Clicks(); break;
                    case "layered": case "hidden": _trial = part.Trim(); Everyday(); _trial = null; break;
                    case "macros": InWord("macros", () => Step("macros", MacroCommands)); break;
                    case "themes": Themes(); break;
                    case "live": LiveTheme(); break;
                    case "rtl": Rtl(); break;
                    case "scale": Scaling(); break;
                }

            Report.Begin("after");
            LogErrors(began);
            Events(began);
            Watch.Save();
            Console.WriteLine(Report.Failures + " failed");
            return Report.Failures > 0 ? 1 : 0;
        }

        // ================= steps =================

        static bool Step(string name, Action f)
        {
            try { _w?.Dismiss(); f(); return true; }
            catch (Exception ex) { Report.Check(name, false, ex.GetType().Name + ": " + ex.Message + " " + (ex.StackTrace ?? "").Split('\n').FirstOrDefault(l => l.Contains("Program."))?.Trim()); Report.Shot("error-" + name); return false; }
            finally { Win.Release(); }
        }

        static void InWord(string part, Action f)
        {
            Report.Begin(part);
            try
            {
                if (!Step("Word starts", () => { _w = Word.Start(); Report.Note("add-ins: " + Word.Try(() => _w.AddIns())); })) return;
                f();
            }
            finally
            {
                if (_w != null)
                {
                    if (_w.App != null) { bool gone = _w.Quit(out long ms); Report.Check("Word closes by its X", gone, ms + " ms"); }
                    else _w.Kill();
                }
                _w = null;
            }
        }

        static void Park() { var r = Win.Rect(Win.GetForegroundWindow()); r.Intersect(Win.Screen); Win.MoveTo(new Point(r.Left + r.Width / 2, r.Bottom - 60)); Thread.Sleep(350); }

        /// <summary>Opens our pane as a user does: a real click on our big ribbon button (set to the view, as in the add-in's settings).</summary>
        static void Open()
        {
            _w.Dismiss();
            string why = ClickRibbon();
            if (Report.Check("our ribbon button is there and clicked", why == "", why)) return;
            Report.Shot("no-ribbon-button");
            string direct = Command(3);
            if (direct != "") throw new Exception("the add-in's command failed too: " + direct);
        }

        static string ClickRibbon()
        {
            var front = Win.GetForegroundWindow();
            var frame = Win.Class(front) == "OpusApp" && Win.Pid(front) == _w.Pid ? front : _w.Frame;
            var seen = new List<string>(); AutomationElement hit = null;
            Word.Until(() =>
            {
                seen.Clear();
                foreach (var h in Win.Descendants(frame).Where(h => Win.Class(h) == "NetUIHWND" && Win.IsWindowVisible(h) && Win.Rect(h).Top < Win.Rect(frame).Top + 120 * Win.Scale(frame)))
                    foreach (var name in new[] { "Klei Kodesh", "כלי קודש" })
                        try
                        {
                            foreach (AutomationElement e in AutomationElement.FromHandle(h).FindAll(TreeScope.Descendants, new PropertyCondition(AutomationElement.NameProperty, name)))
                            {
                                var c = e.Current; seen.Add(c.ControlType.ProgrammaticName + " " + c.AutomationId + " " + c.BoundingRectangle);
                                if ((c.ControlType == ControlType.Button || c.ControlType == ControlType.SplitButton) && !c.BoundingRectangle.IsEmpty && c.BoundingRectangle.Height > 0
                                    && (hit == null || c.BoundingRectangle.Height > hit.Current.BoundingRectangle.Height)) hit = e;
                            }
                        }
                        catch (ElementNotAvailableException) { hit = null; }
                return hit != null;
            }, 8000, 300);
            if (_seen == null) { _seen = string.Join("; ", seen); Report.Note("our ribbon button as seen by UI Automation: " + _seen); }
            if (hit == null) return "not found; with that name: " + string.Join("; ", seen);
            var r = hit.Current.BoundingRectangle;
            Win.Click(new Point((int)(r.X + r.Width / 2), (int)(r.Y + r.Height / 4)));   // the upper part of a large split button is the button
            return "";
        }
        static string _seen;

        /// <summary>The add-in's command: 1 by name from outside Word, 2 by name from inside Word, 3 through its .NET interface inside Word. "" = done.</summary>
        static string Command(int way)
        {
            try
            {
                if (way == 1) { ByName(_w.AddIn(OurId), View); return ""; }
                string dll = Path.Combine(Path.GetDirectoryName(Path.GetDirectoryName(Word.LogFile)), "KleiKodesh.dll");
                return Word.Try(() => (string)_w.AddIn(StockId).RunOther(OurId, View, way == 3 ? dll : "", "KleiKodesh.Ribbon.IVbaCommands"));
            }
            catch (Exception ex) { return Told(ex); }
        }
        static void ByName(object target, string name) => target.GetType().InvokeMember(name, System.Reflection.BindingFlags.InvokeMethod, null, target, null);
        static string Told(Exception ex) { ex = ex.InnerException ?? ex; return "0x" + ex.HResult.ToString("X8") + " " + ex.Message; }

        /// <summary>Not about the bar: do the add-in's macro commands answer here? A real VBA macro, and two twins of its object that differ only in a Hebrew name.</summary>
        static void MacroCommands()
        {
            Report.Note("macros: ANSI code page " + System.Text.Encoding.Default.CodePage);
            string T(string s) => s == "" ? "works" : s;
            Report.Note("macros: by name from outside: " + T(Command(1)));
            Report.Note("macros: by name inside Word: " + T(Command(2)));
            Report.Note("macros: through the interface: " + T(Command(3)));
            foreach (bool hebrew in new[] { false, true })
            {
                string s = ""; try { ByName(Word.Try(() => (object)_w.AddIn(StockId).Names(hebrew)), "Hello"); } catch (Exception ex) { s = Told(ex); }
                Report.Note("macros: twin object " + (hebrew ? "with" : "without") + " a Hebrew name, by name from outside: " + T(s));
            }
            try
            {
                dynamic doc = Word.Try(() => (object)_w.App.ActiveDocument);
                dynamic module = Word.Try(() => (object)doc.VBProject.VBComponents.Add(1));
                string Body(string name, string target, string call) => "Function " + name + "() As String\r\nOn Error Resume Next\r\nDim o As Object\r\nSet o = " + target + "\r\nIf Err.Number = 0 Then o." + call + "\r\n" + name + " = Err.Number & \" \" & Err.Description\r\nEnd Function\r\n";
                Word.Try(() => module.CodeModule.AddFromString(
                    Body("OursByName", "Application.COMAddIns(\"" + OurId + "\").Object", View) +
                    Body("TwinEnglish", "Application.COMAddIns(\"" + StockId + "\").Object.Names(False)", "Hello") +
                    Body("TwinHebrew", "Application.COMAddIns(\"" + StockId + "\").Object.Names(True)", "Hello")));
                foreach (var f in new[] { "OursByName", "TwinEnglish", "TwinHebrew" })
                    Report.Note("macros: real VBA, " + f + ": error " + Word.Try(() => (string)_w.App.Run(f)));
            }
            catch (Exception ex) { Report.Note("macros: real VBA could not be tried: " + Told(ex)); }
            try { ((dynamic)_w.App.ActiveDocument).Saved = true; } catch (Exception) { }   // no "save?" at the end
        }

        /// <summary>Our bars in a window (zero: any), once there are n and they stand still.</summary>
        /// <summary>
        /// Looks at our bar on the screen all the time while the action runs and 1.5 s after it, or after the bar came on a slow machine: a flash of black (the theme is
        /// light in these steps), and how long after it came its buttons are seen. A layered window is empty until it is painted.
        /// </summary>
        static void Watching(string stage, Action act)
        {
            bool stop = false; int looks = 0, dark = 0, worst = 0; long painted = -1; var came = new Stopwatch(); Bitmap picture = null;
            var eye = Task.Run(() =>
            {
                while (!Volatile.Read(ref stop))
                {
                    try
                    {
                        var p = Pane.Ours(_w.Pid).FirstOrDefault();
                        if (p == null) { Thread.Sleep(5); continue; }
                        if (!came.IsRunning) came.Start();
                        var px = new Pixels(p.BarR); looks++;
                        int black = px.Share(p.BarR, 0x000000);
                        if (black > 30) { dark++; if (black > worst) { worst = black; picture?.Dispose(); picture = Win.Shot(Rectangle.Inflate(p.BarR, 20, 20)); } }
                        if (painted < 0 && px.Ink(p.Box(3, _rtl), px.Common(p.BarR), out _) > 5) painted = came.ElapsedMilliseconds;
                    }
                    catch { }                                               // the pane went away while we looked
                }
            });
            try { act(); Word.Until(() => Volatile.Read(ref looks) > 0, 20000, 50); Thread.Sleep(1500); } finally { Volatile.Write(ref stop, true); eye.Wait(5000); }
            Report.Check(stage + ": no black flash of our bar", looks > 5 && dark == 0, looks + " looks, " + dark + " black, at worst " + worst + "%; buttons seen " + painted + " ms after the bar came");
            // until it is painted, Office's own title shows through it
            Report.Check(stage + ": our bar is painted as soon as it is there", painted >= 0 && painted <= 250, painted + " ms");
            if (picture != null) { picture.Save(System.IO.Path.Combine(Report.Folder, stage.Replace(' ', '-') + "-black-flash.png")); picture.Dispose(); }
        }

        static List<Pane> Bars(int n, IntPtr root = default, int ms = 8000)
        {
            List<Pane> now = null; string last = null; var still = Stopwatch.StartNew();
            Word.Until(() =>
            {
                now = Pane.Ours(_w.Pid).Where(p => root == default || p.Root == root).ToList();
                string at = string.Join(";", now.Select(p => p.Bar + " " + p.BarR + p.WorkR));
                if (at != last) { last = at; still.Restart(); }
                return now.Count == n && still.ElapsedMilliseconds > 500;
            }, ms, 80);
            return now;
        }
        static Pane Bar(string stage, IntPtr root = default)
        {
            var w = Stopwatch.StartNew();
            var all = Bars(1, root);
            if (Report.Check(stage + ": our bar is there", all.Count == 1, all.Count + " found, " + w.ElapsedMilliseconds + " ms")) return InFront(stage, all[0]);
            Report.Shot(stage + "-no-bar");
            if (all.Count == 0) { Report.Note("log: " + string.Join(" / ", Word.Log().Reverse().Take(6).Reverse())); throw new Exception("no bar: the rest of this step cannot run"); }
            return InFront(stage, all.Last());
        }
        static string _ordered;
        /// <summary>Set only in the trial parts: what the test itself does to our bar when it is not seen. Null everywhere else: then the test only looks.</summary>
        static string _trial;
        internal static IntPtr OfficesTitle(Pane o) => Win.Inside(o.Strip).FirstOrDefault(h => Win.Class(h) == "NetUINativeHWNDHost" && Win.Rect(h).IntersectsWith(o.Title));
        internal static void Apply(Pane o, string trial)
        {
            if (trial == "layered") Win.Layered(o.Bar, true);
            if (trial == "hidden") { var t = OfficesTitle(o); if (t != IntPtr.Zero) Win.ShowWindow(t, 0); }
            Win.ToFront(o.Bar); Win.Redraw(o.Bar);
        }
        /// <summary>Is our hide button on the screen? Office's own strip has none, so it tells whose title is seen.</summary>
        static bool Seen(Pane o) { var px = new Pixels(o.BarR); return px.Ink(o.Box(3, _rtl), px.Common(o.BarR), out _) > 5; }
        /// <summary>
        /// Does the user see our bar, and does it get the mouse? If not: a failure, with the windows' order.
        /// The test only looks: it never moves or changes our bar or Office's title.
        /// </summary>
        static Pane InFront(string stage, Pane o)
        {
            Park(); o.Read();
            var at = Pane.Mid(o.Box(4, _rtl)); var over = Win.At(at);
            bool front = over == o.Bar || over != IntPtr.Zero && Win.Root(over) != o.Root;           // another program's window or a dialog over it is not Office's title
            bool seen = Seen(o);
            if (_ordered != Report.Part) { _ordered = Report.Part; Report.Note(stage + ": windows of the strip, front first: " + Win.Children(o.Strip)); }
            string since = Watch.Since(12);
            if (!front || !seen) Report.Note(stage + ": windows before this: " + since);
            bool ok = Report.Check(stage + ": our bar gets the mouse, not Office's title", front, front ? "" : "in front: " + Win.Describe(over));
            ok &= Report.Check(stage + ": our bar is what the user sees", seen, seen ? "" : "no hide button on the screen");
            if (!ok) Report.Shot(stage + "-behind");
            if (!ok && _trial != null)
            {
                Apply(o, _trial); Thread.Sleep(500);
                Report.Note(stage + ": trial \"" + _trial + "\" applied by the test: mouse " + (Win.At(at) == o.Bar) + ", seen " + Seen(o));
                Watch.Say("the test applied its trial"); Report.Trial = true;
            }
            return o.Read();
        }
        /// <summary>Office remembers a pane left floating: docks it as a user does, by a double click on its title.</summary>
        static Pane Docked(string stage)
        {
            var o = Bar(stage);
            if (!Floats(o)) return o;
            Report.Note(stage + ": Office opened it floating, as it was left; double click to dock it");
            Win.DoubleClick(o.Empty(_rtl)); Thread.Sleep(1500);
            return Bar(stage + " docked");
        }
        static Pane Stock()
        {
            Pane p = null;
            Word.Until(() => (p = Pane.Stock((IntPtr)(long)_w.AddIn(StockId).Content())) != null, 5000);
            return p;
        }

        /// <summary>The bar covers the title area, only our parts are on it, and - given a stock pane - it matches Office's own.</summary>
        static void Verify(string stage, Pane o, Pane stock = null)
        {
            Park(); o.Read();
            string at = "bar " + o.BarR + ", strip " + o.StripR + " " + Win.Class(o.Strip) + ", pane " + o.WorkR + " " + Win.Class(o.Work) + ", scale " + o.S;
            int side = o.WorkR.Left - o.StripR.Left, top = o.StripR.Top + Math.Min(Math.Max(side, 0), (o.WorkR.Top - o.StripR.Top) / 4);
            Report.Check(stage + ": covers the strip", Math.Abs(o.BarR.Left - o.WorkR.Left) <= 1 && Math.Abs(o.BarR.Right - o.WorkR.Right) <= 1 && Math.Abs(o.BarR.Bottom - o.WorkR.Top) <= 1 && Math.Abs(o.BarR.Top - top) <= 1, at);
            var seen = Win.At(Pane.Mid(o.Box(4, _rtl)));
            Report.Check(stage + ": nothing lies over it", seen == o.Bar, Win.Describe(seen));
            Report.Check(stage + ": a layer of its own, in front, as in every Word", (Win.ExStyle(o.Bar) & 0x80000) != 0 && Win.Inside(o.Strip).FirstOrDefault() == o.Bar, "ex style " + Win.ExStyle(o.Bar).ToString("X8") + ", first in the strip: " + Win.Class(Win.Inside(o.Strip).FirstOrDefault()));

            var px = new Pixels(Rectangle.Inflate(o.StripR, 4, 4));
            var hide = o.Box(3, _rtl); var pop = o.Box(1, _rtl); var close = o.Box(4, _rtl);
            int back = px.Common(o.BarR);
            // what is on the bar beside the three boxes: the selector at the far side, then nothing up to the hide button
            var rest = _rtl ? Rectangle.FromLTRB(hide.Right, o.BarR.Top + 2, o.BarR.Right - o.Px(9), o.BarR.Bottom) : Rectangle.FromLTRB(o.BarR.Left + o.Px(9), o.BarR.Top + 2, hide.Left, o.BarR.Bottom);
            var groups = px.Groups(rest, back, o.Px(24));
            Report.Check(stage + ": only the selector beside the buttons", groups.Count == 1 && (_rtl ? o.BarR.Right - groups[0].Right : groups[0].Left - o.BarR.Left) < o.Px(24), "ink at " + string.Join(" ", groups.Select(g => (g.Left - o.BarR.Left) + "-" + (g.Right - o.BarR.Left))) + " of " + o.BarR.Width);
            int free = groups.Count == 0 ? rest.Width : _rtl ? groups[0].Left - hide.Right : hide.Left - groups[groups.Count - 1].Right;
            Report.Check(stage + ": a button's width is free to drag by", free >= o.Px(32), free + " px of bar " + o.BarR.Width);
            // the selector never goes away: its icon at least is there, whatever the width
            Report.Check(stage + ": the selector is there", groups.Count > 0, groups.Count + " groups of ink");
            int stray = 0;
            foreach (var gap in _rtl ? new[] { (o.BarR.Left + o.Px(9), close.Left), (close.Right, pop.Left), (pop.Right, hide.Left) } : new[] { (hide.Right, pop.Left), (pop.Right, close.Left) })
                if (gap.Item2 > gap.Item1) stray += px.Ink(Rectangle.FromLTRB(gap.Item1, o.BarR.Top + 2, gap.Item2, o.BarR.Bottom), back, out _, 12);
            foreach (var b in new[] { hide, pop, close }) stray += px.Ink(Rectangle.FromLTRB(b.Left, o.BarR.Top + 2, b.Right, b.Top), back, out _, 12);
            Report.Check(stage + ": nothing shows through between the buttons", stray == 0, stray + " px");
            foreach (var (name, b) in new[] { ("pop-out", pop), ("hide", hide), ("close", close) })
            {
                int n = px.Ink(b, back, out var ink);
                // the glyph's line is OfficeTitleStrip's, which is Office's X's: 7 px and 16 dip below the strip's top
                int dx = ink.Left + ink.Right - b.Left - b.Right, line = o.StripR.Top + 7 + o.Px(16), dy = ink.Top + ink.Bottom - 2 * line;
                Report.Check(stage + ": " + name + " glyph in its box", n > 5 && Math.Abs(dx) <= o.Px(4) && (name == "hide" || Math.Abs(dy) <= o.Px(4)) && ink.Width < b.Width - 2, n + " px at " + ink + ", box " + b + ", off its line " + dx / 2.0 + "," + dy / 2.0);
                double mid = (ink.Top + ink.Bottom - b.Top - b.Bottom) / 2.0;      // what the user sees when the button is lit: the glyph in the middle of its box
                Report.Check(stage + ": " + name + " glyph in the middle of its box", Math.Abs(dx) <= o.Px(2) && Math.Abs(mid) <= o.Px(2), "off by " + dx / 2.0 + " across, " + mid + " down (px)");
            }
            Report.Shot(stage + "-bar", Rectangle.Inflate(new Rectangle(o.StripR.Left, o.StripR.Top, o.StripR.Width, o.StripR.Height > 200 ? 200 : o.StripR.Height), 6, 6));

            if (stock == null) return;
            stock.Read();
            var sp = new Pixels(Rectangle.Inflate(stock.StripR, 4, 4));
            var title = stock.Title; title = Rectangle.FromLTRB(title.Left, title.Top + stock.Px(6), title.Right, title.Bottom);
            int sback = sp.Common(title);
            var sg = sp.Groups(title, sback, stock.Px(8));
            Report.Shot(stage + "-stock", Rectangle.Inflate(new Rectangle(stock.StripR.Left, stock.StripR.Top, stock.StripR.Width, Math.Min(200, stock.StripR.Height)), 6, 6));
            Report.Check(stage + ": background as Office's strip", Pixels.Diff(back, sback) <= 3, "ours " + Pixels.Hex(back) + ", Office " + Pixels.Hex(sback));
            Report.Check(stage + ": title height as Office's", Math.Abs((o.WorkR.Top - o.StripR.Top) - (stock.WorkR.Top - stock.StripR.Top)) <= 1, "ours " + (o.WorkR.Top - o.StripR.Top) + ", Office " + (stock.WorkR.Top - stock.StripR.Top));
            Report.Note(stage + ": Office's own title ink at " + string.Join(" ", sg.Select(g => (g.Left - stock.WorkR.Left) + "-" + (g.Right - stock.WorkR.Left) + "/" + (g.Top - stock.StripR.Top) + "-" + (g.Bottom - stock.StripR.Top))) + " of " + stock.WorkR.Width + "x" + (stock.WorkR.Top - stock.StripR.Top));
            if (sg.Count < 2) { Report.Check(stage + ": Office's X found on the stock pane", false, sg.Count + " groups of ink"); return; }
            var sx = _rtl ? sg.First() : sg.Last();
            px.Ink(close, back, out var ox);
            double fromEdge(Rectangle g, Pane p) => _rtl ? (g.Left + g.Right) / 2.0 - p.WorkR.Left : p.WorkR.Right - (g.Left + g.Right) / 2.0;
            double ex = fromEdge(ox, o) - fromEdge(sx, stock), ey = (ox.Top + ox.Bottom) / 2.0 - o.StripR.Top - ((sx.Top + sx.Bottom) / 2.0 - stock.StripR.Top);
            Report.Check(stage + ": X where Office's X stands", Math.Abs(ex) <= o.Px(2) && Math.Abs(ey) <= o.Px(2), "off by " + ex + " across, " + ey + " down (px); ours " + ox.Size + ", Office " + sx.Size);
        }

        /// <summary>A window of Word that was not there before.</summary>
        static IntPtr NewTop(HashSet<IntPtr> before, Func<IntPtr, bool> f, int ms = 4000)
        {
            IntPtr h = IntPtr.Zero;
            Word.Until(() => (h = Win.Tops(_w.Pid).FirstOrDefault(t => !before.Contains(t) && f(t))) != IntPtr.Zero, ms, 50);
            return h;
        }
        static HashSet<IntPtr> Tops() => new HashSet<IntPtr>(Win.Tops(_w.Pid));
        static bool IsMenu(IntPtr h) => Win.Class(h).StartsWith("WindowsForms10") && Win.Rect(h).Height > 100 && (Win.Style(h) & 0x00040000) == 0;
        static bool IsPopOut(IntPtr h) => Win.Class(h).StartsWith("WindowsForms10") && Win.Rect(h).Height > 200 && (Win.Style(h) & 0x00040000) != 0;

        static IntPtr OpenMenu(string stage, Point at)
        {
            var before = Tops();
            Win.Click(at);
            var menu = NewTop(before, IsMenu);
            Report.Check(stage + ": the selector opens its menu", menu != IntPtr.Zero, menu == IntPtr.Zero ? "" : Win.Rect(menu).ToString());
            if (menu == IntPtr.Zero) { Report.Shot(stage + "-no-menu"); throw new Exception("no menu"); }
            Thread.Sleep(250);
            return menu;
        }
        static List<(string Name, Rectangle R)> Rows(IntPtr menu)
        {
            var rows = new List<(string, Rectangle)>();
            foreach (AutomationElement e in AutomationElement.FromHandle(menu).FindAll(TreeScope.Descendants, new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.MenuItem)))
            { var r = e.Current.BoundingRectangle; rows.Add((e.Current.Name, new Rectangle((int)r.X, (int)r.Y, (int)r.Width, (int)r.Height))); }
            return rows;
        }
        static void Choose(string stage, IntPtr menu, string row)
        {
            var rows = Rows(menu);
            var hit = rows.FirstOrDefault(r => r.Name == row);
            if (hit.Name == null) throw new Exception("menu row '" + row + "' not found among: " + string.Join(", ", rows.Select(r => r.Name)));
            Win.Click(new Point(hit.R.Left + hit.R.Width / 2, hit.R.Top + hit.R.Height / 2));
        }
        static bool Logged(int from, string text, int ms = 5000) => Word.Until(() => Word.Log().Skip(from).Any(l => l.Contains(text)), ms);
        static bool Floats(Pane p) => p.Root != _w.Frame && Win.Class(p.Root) != "OpusApp";

        // ================= the everyday use of the bar =================

        static void Everyday() => InWord(_trial == null ? "main" : "trial " + _trial, () =>
        {
            Pane o = null, s = null;
            if (!Step("both panes open", () =>
            {
                Word.Try(() => (long)_w.AddIn(StockId).Show(0, 420));
                Watching("opening", Open); o = Docked("opened"); s = Stock();
                if (s == null) Report.Check("stock pane found", false, "its strip was not found");
                Report.Shot("opened");
                Verify("opened", o, s);
            }) && o == null) return;

            Step("hover", () =>
            {
                o = Bar("hover");
                foreach (var (name, r) in new[] { ("close", o.Box(4, _rtl)), ("pop-out", o.Box(1, _rtl)), ("hide", o.Box(3, _rtl)) })
                {
                    Park(); var before = Tops();
                    int calm = new Pixels(r).At(r.Left + 2, r.Bottom - 3);
                    Win.Glide(Pane.Mid(r)); var lit = Stopwatch.StartNew();
                    int hot; while (Pixels.Diff(calm, hot = new Pixels(r).At(r.Left + 2, r.Bottom - 3)) <= 3 && lit.ElapsedMilliseconds < 3000) Thread.Sleep(20);
                    long after = lit.ElapsedMilliseconds;
                    var tip = NewTop(before, h => Win.Class(h).StartsWith("WindowsForms10"), 2500);
                    Report.Check("hover: " + name + " lights up", Pixels.Diff(calm, hot) > 3, Pixels.Hex(calm) + " -> " + Pixels.Hex(hot) + ", " + after + " ms");
                    Report.Check("hover: " + name + " shows its tooltip", tip != IntPtr.Zero, tip == IntPtr.Zero ? "" : Win.Rect(tip).ToString());
                    if (name == "close") Report.Shot("hover-close", Rectangle.Inflate(new Rectangle(o.BarR.Left, o.BarR.Top, o.BarR.Width, 120), 10, 10));
                }
                Park();
                var c = o.Box(4, _rtl);
                Report.Check("hover: gone when the mouse leaves", new Pixels(c).Ink(new Rectangle(c.Left, c.Bottom - 3, c.Width, 2), new Pixels(o.BarR).Common(o.BarR), out _, 3) == 0);
            });

            Step("stays in front", () =>
            {
                o = Bar("before the clicks");
                Win.Click(new Point(o.WorkR.Left + o.WorkR.Width / 2, o.WorkR.Bottom - o.Px(60))); Thread.Sleep(700);
                o = Bar("after a click in the pane");
                var doc = Win.Descendants(_w.Frame).Where(h => Win.Class(h) == "_WwG" && Win.IsWindowVisible(h)).Select(Win.Rect).First();
                Win.Click(new Point(doc.Left + doc.Width / 2, doc.Top + doc.Height * 3 / 4)); Thread.Sleep(700);
                Bar("after a click in the document");
                Win.Click(o.Empty(_rtl)); Thread.Sleep(700);
                Bar("after a click on the empty part");
                Win.SetForegroundWindow(Win.AllTops().First(h => Win.Class(h) == "Shell_TrayWnd")); Thread.Sleep(700);
                _w.Activate(_w.Frame); Thread.Sleep(700);
                Bar("after leaving Word and coming back");
            });

            Step("selector", () =>
            {
                o = Bar("selector");
                var menu = OpenMenu("selector", o.SelectorPoint(_rtl));
                Report.Shot("menu");
                Report.Note("menu rows: " + string.Join(", ", Rows(menu).Select(r => r.Name)));
                Win.Click(o.SelectorPoint(_rtl));
                Report.Check("selector: a second click closes the menu", Word.Until(() => !Win.IsWindow(menu) || !Win.IsWindowVisible(menu), 2000) && NewTop(Tops(), IsMenu, 500) == IntPtr.Zero);
                Thread.Sleep(600);
                menu = OpenMenu("selector again", o.SelectorPoint(_rtl));
                int from = Word.Log().Length;
                Choose("selector", menu, OtherView);
                Report.Check("selector: a menu row switches the view", Logged(from, "side pane shows " + OtherViewId, 15000));
                Thread.Sleep(1500);
                Verify("after switching view", Bar("after switching view"));
                Report.Shot("switched");
            });

            Step("pop-out", () =>
            {
                o = Bar("pop-out"); var before = Tops();
                Win.Click(Pane.Mid(o.Box(1, _rtl)));
                var win = NewTop(before, IsPopOut, 6000);
                Report.Check("pop-out: the pane becomes a window", win != IntPtr.Zero, win == IntPtr.Zero ? "" : Win.Rect(win).ToString());
                if (win == IntPtr.Zero) { Report.Shot("no-pop-out"); throw new Exception("no window"); }
                Report.Check("pop-out: the docked pane is gone", Bars(0).Count == 0);
                Thread.Sleep(800); Report.Shot("popped-out");
                var c = Win.Client(win); float z = Win.Scale(win);
                Win.Click(new Point(_rtl ? c.Left + (int)(3.5 * 46 * z) : c.Right - (int)(3.5 * 46 * z), c.Top + (int)(16 * z)));
                Report.Check("pop-in: the window is gone", Word.Until(() => !Win.IsWindow(win) || !Win.IsWindowVisible(win), 4000));
                Verify("after pop-in", Bar("after pop-in"), Stock());
            });

            Step("hide", () =>
            {
                o = Bar("hide");
                Win.Click(Pane.Mid(o.Box(3, _rtl)));
                Report.Check("hide: the pane is hidden", Bars(0).Count == 0);
                int from = Word.Log().Length;
                Watching("showing again", Open);
                Verify("after hide and show", Bar("after hide and show"), Stock());
                Report.Check("hide: the views were kept", !Word.Log().Skip(from).Any(l => l.Contains(View + ": view built")));
            });

            Step("width", () =>
            {
                foreach (bool stock in new[] { false, true })
                {
                    Pane p = stock ? Stock() : Bar("width");
                    int was = p.StripR.Width, now = was;
                    // the border between the document and the pane: ours stands at the right, the stock pane at the left
                    int edge = stock ? p.StripR.Right : p.StripR.Left, y = p.WorkR.Top + p.WorkR.Height / 2, dir = stock ? 1 : -1;
                    foreach (int d in new[] { 0, 2, -2, 4, -4, 7, -7 })
                    {
                        void Pull() => Win.Drag(new Point(edge + d, y), new Point(edge + d + dir * 90, y), 20);
                        if (stock) Pull(); else Watching("widening " + d, Pull);
                        Thread.Sleep(700);
                        var q = stock ? Stock() : Bars(1).FirstOrDefault();
                        now = q?.StripR.Width ?? -1;
                        if (Math.Abs(now - was) > 20) break;
                    }
                    if (stock) Report.Check("width: the stock pane resizes by its border too", Math.Abs(now - was) > 20, was + " -> " + now);
                    else { Report.Check("width: our pane resizes by its border", now - was > 20, was + " -> " + now); Verify("after a width change", Bar("after a width change")); }
                }
            });

            Step("dock by the menu", () =>
            {
                o = Bar("dock"); var frame = Win.Rect(_w.Frame);
                Choose("dock", OpenMenu("dock", o.SelectorPoint(_rtl)), "Dock left");
                Report.Check("dock: at the left", Word.Until(() => Bars(1, default, 1500) is var b && b.Count == 1 && b[0].BarR.Left < frame.Left + frame.Width / 2 && b[0].BarR.Right < frame.Left + frame.Width * 2 / 3, 8000));
                Verify("docked left", Bar("docked left"), Stock());
                Report.Shot("docked-left");
                Choose("dock", OpenMenu("dock back", Bar("dock back").SelectorPoint(_rtl)), "Dock right");
                Report.Check("dock: back at the right", Word.Until(() => Bars(1, default, 1500) is var b && b.Count == 1 && b[0].BarR.Left > frame.Left + frame.Width / 2, 8000));
                Verify("docked right", Bar("docked right"));
            });

            Step("dragging the empty part", () =>
            {
                s = Stock(); var middle = new Point(Win.Screen.Width / 2, Win.Screen.Height / 2);
                Point Blank(Pane p) => new Point(p.WorkR.Left + p.WorkR.Width / 2, p.WorkR.Top - p.Px(14));
                Win.Drag(Blank(s), middle); Thread.Sleep(1200);
                s = Stock(); bool stockFloats = s != null && Floats(s);
                Report.Check("drag: the stock pane leaves its place", stockFloats, s == null ? "gone" : Win.Class(s.Root) + " " + s.StripR);
                Report.Shot("stock-floating");
                if (stockFloats) { Win.DoubleClick(Blank(s)); Thread.Sleep(1200); s = Stock(); }
                bool stockBack = s != null && !Floats(s);
                Report.Note("a double click on the floating stock title docks it: " + stockBack);
                if (!stockBack) { Word.Try(() => { _w.AddIn(StockId).SetDock(0); return 0; }); Thread.Sleep(1000); }

                o = Bar("drag");
                Win.Drag(o.Empty(_rtl), middle); Thread.Sleep(1200);
                o = Bar("floating"); bool floats = Floats(o);
                Report.Check("drag: our pane leaves its place as Office's does", floats == stockFloats, Win.Class(o.Root) + " " + o.StripR);
                Report.Shot("floating");
                if (!floats) return;
                Verify("floating", o);
                var menu = OpenMenu("floating", o.SelectorPoint(_rtl)); Win.Key(0x1B); Thread.Sleep(500);
                var frame = Win.Rect(_w.Frame);
                Win.Drag(Bar("before redocking").Empty(_rtl), new Point(frame.Right - 12, frame.Top + frame.Height / 2), 60); Thread.Sleep(1500);
                o = Bar("dropped at the edge");
                bool docked = !Floats(o);
                Report.Note("dragged to the right edge it docks: " + docked);
                if (!docked)
                {
                    Win.DoubleClick(o.Empty(_rtl)); Thread.Sleep(1500);
                    o = Bar("double click");
                    Report.Check("drag: a double click on the empty part docks it as Office's", !Floats(o) == stockBack, Win.Class(o.Root) + " " + o.StripR);
                }
                if (Floats(o)) Choose("redock", OpenMenu("redock", o.SelectorPoint(_rtl)), "Dock right");
                Report.Check("drag: docked again", Word.Until(() => Bars(1, default, 1500) is var b && b.Count == 1 && !Floats(b[0]), 8000));
                Verify("docked again", Bar("docked again"), Stock());
            });

            Step("minimize and restore", () =>
            {
                Win.ShowWindow(_w.Frame, 6); Thread.Sleep(1000); Win.ShowWindow(_w.Frame, 9); Thread.Sleep(800); _w.Activate(_w.Frame);
                Verify("after minimize and restore", Bar("after minimize and restore"), Stock());
                Win.ShowWindow(_w.Frame, 9); Thread.Sleep(1200);         // no longer maximized: another height and place
                Verify("in a smaller Word window", Bar("in a smaller Word window"));
                _w.Maximize();
            });

            Step("second document window", () =>
            {
                var before = Tops();
                Word.Try(() => { _w.App.Documents.Add(); return 0; });
                var second = NewTop(before, h => Win.Class(h) == "OpusApp", 10000);
                if (second == IntPtr.Zero) throw new Exception("no second window");
                Thread.Sleep(1500); _w.Maximize(second); Thread.Sleep(800);
                Open();
                Verify("second window", Bar("second window", second));
                Report.Shot("second-window");
                _w.Activate(_w.Frame); Thread.Sleep(600);
                Verify("first window again", Bar("first window again", _w.Frame), Stock());
                _w.Activate(second); Thread.Sleep(600);
                Verify("second window again", Bar("second window again", second));
                Win.Click(Pane.Mid(Bar("second window button", second).Box(3, _rtl)));
                Report.Check("second window: its hide button hides its own pane", Bars(0, second).Count == 0 && Bars(1, _w.Frame).Count == 1);
                Open(); Bar("second window shown", second);
                Word.Try(() => { _w.App.ActiveDocument.Close(0); return 0; });
                Report.Check("second window: closed with its pane", Word.Until(() => !Win.IsWindow(second) || !Win.IsWindowVisible(second), 8000));
                _w.Activate(_w.Frame);
                Verify("first window alone", Bar("first window alone"));
            });

            Step("two side panes", () =>
            {
                Choose("two panes", OpenMenu("two panes", Bar("two panes").SelectorPoint(_rtl)), "Open New Side Pane");
                var two = Bars(2);
                Report.Check("two panes: each has its bar", two.Count == 2, two.Count + " found");
                Report.Shot("two-panes");
                foreach (var p in two) Verify("pane at " + p.BarR.Left, p);
                if (two.Count == 2) { Win.Click(Pane.Mid(two[1].Box(4, _rtl))); Report.Check("two panes: X closes only its own", Bars(1).Count == 1 && Bars(1)[0].Bar == two[0].Bar); }
            });

            Step("close", () =>
            {
                int from = Word.Log().Length;
                var x = Bar("close").Box(4, _rtl);                // its outermost corner: ours too, not Office's own X under it ("two panes" clicks the middle)
                Win.Click(new Point(_rtl ? x.Left : x.Right - 1, x.Top));
                Report.Check("close: the pane is closed for good", Bars(0).Count == 0 && Logged(from, "side pane closed; 0 left"));
                Open();
                Verify("opened again after X", Bar("opened again after X"), Stock());
            });
        });

        // ================= colours =================

        static readonly (int Code, string Name)[] ThemeCodes = { (0, "Colorful"), (3, "Dark Gray"), (4, "Black"), (5, "White") };

        static void Themes()
        {
            foreach (var t in ThemeCodes)
            {
                bool offered = true;
                InWord("choosing " + t.Name, () => Step("choose", () => offered = PickTheme(t.Name)));   // the registry value alone is not taken at the start
                if (!offered) continue;
                InWord("theme " + t.Name, () => Step("theme", () =>
                {
                    Word.Try(() => (long)_w.AddIn(StockId).Show(0, 420));
                    Open(); var o = Docked(t.Name);
                    Report.Shot("window");
                    Verify(t.Name, o, Stock());
                    int office = new Pixels(Stock().Title).Common(Stock().Title);
                    Report.Check(t.Name + ": Word really is in this theme", (office & 255) < 128 == (t.Name == "Black" || t.Name == "Dark Gray"), "Office's strip " + Pixels.Hex(office) + ", registry " + Registry.CurrentUser.OpenSubKey(OfficeCommon)?.GetValue("UI Theme"));
                    var menu = OpenMenu(t.Name, o.SelectorPoint(_rtl)); Report.Shot("menu"); Win.Key(0x1B); Thread.Sleep(500);
                    var before = Tops();
                    Win.Click(Pane.Mid(Bar(t.Name + " pop-out").Box(1, _rtl)));
                    var win = NewTop(before, IsPopOut, 6000); Thread.Sleep(600);
                    if (win == IntPtr.Zero) throw new Exception("no pop-out window");
                    var c = Win.Client(win); int sback = new Pixels(Stock().Title).Common(Stock().Title), wback = new Pixels(new Rectangle(c.Left, c.Top, c.Width, 24)).Common(new Rectangle(c.Left, c.Top, c.Width, 24));
                    Report.Check(t.Name + ": the pop-out window's title as Office's strip", Pixels.Diff(wback, sback) <= 3, Pixels.Hex(wback) + " / " + Pixels.Hex(sback));
                    Report.Shot("popped-out");
                }));
            }
        }

        /// <summary>The theme changed as a user does, in Word's Options, with the panes open.</summary>
        static void LiveTheme()
        {
            InWord("theme while open", () => Step("panes", () =>
            {
                Word.Try(() => (long)_w.AddIn(StockId).Show(0, 420));
                Open(); Verify("start", Docked("start"), Stock());
                int last = -1;
                foreach (var name in new[] { "Black", "White", "Dark Gray", "Black", "Colorful" })
                {
                    bool offered = true;
                    if (!Step("change to " + name, () => offered = PickTheme(name))) { foreach (var d in Win.Tops(_w.Pid).Where(h => Win.Class(h) == "NUIDialog")) Report.Note("left open: " + Win.Describe(d)); _w.Dismiss(); return; }
                    if (!offered) continue;
                    Thread.Sleep(2500);
                    var s = Stock(); int now = new Pixels(s.Title).Common(s.Title);
                    Report.Check(name + " live: Office's own strip changed", now != last, Pixels.Hex(now)); last = now;
                    Report.Shot(name + "-live");
                    Verify(name + " live", Bar(name + " live"), s);
                }
            }));
        }

        static bool PickTheme(string name)
        {
            var before = Tops();
            Task.Run(() => { try { _w.App.CommandBars.ExecuteMso("ApplicationOptionsDialog"); } catch { } });
            var dialog = NewTop(before, h => Win.Class(h) == "NUIDialog", 10000);
            if (dialog == IntPtr.Zero) throw new Exception("Word's Options did not open");
            Thread.Sleep(1500);
            AutomationElement combo = null;
            Word.Until(() =>
            {
                foreach (AutomationElement e in AutomationElement.FromHandle(dialog).FindAll(TreeScope.Descendants, new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.ComboBox)))
                    if (e.Current.Name.IndexOf("theme", StringComparison.OrdinalIgnoreCase) >= 0) combo = e;
                return combo != null;
            }, 8000, 300);
            if (combo == null) { Report.Shot("options"); throw new Exception("no Office Theme list in Options"); }
            var r = combo.Current.BoundingRectangle;
            Win.Click(new Point((int)(r.Right - 8), (int)(r.Top + r.Height / 2))); Thread.Sleep(900);
            AutomationElement item = null;
            Word.Until(() =>
            {
                foreach (var top in Win.Tops(_w.Pid).Where(h => h != _w.Frame))
                    foreach (AutomationElement e in AutomationElement.FromHandle(top).FindAll(TreeScope.Descendants, new PropertyCondition(AutomationElement.NameProperty, name)))
                        if (e.Current.ControlType == ControlType.ListItem && !e.Current.BoundingRectangle.IsEmpty) item = e;
                return item != null;
            }, 5000, 300);
            Report.Shot("options-list");
            if (item == null)
            {
                Win.Key(0x1B); Thread.Sleep(400); Win.Key(0x1B); Thread.Sleep(800);      // the list, then the dialog
                Report.Skip("theme " + name, "this Word does not offer it"); return false;
            }
            var i = item.Current.BoundingRectangle;
            Win.Click(new Point((int)(i.X + i.Width / 2), (int)(i.Y + i.Height / 2))); Thread.Sleep(500);
            var ok = AutomationElement.FromHandle(dialog).FindFirst(TreeScope.Descendants, new AndCondition(new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Button), new PropertyCondition(AutomationElement.NameProperty, "OK")));
            if (ok == null) throw new Exception("no OK button");
            var b = ok.Current.BoundingRectangle;
            Win.Click(new Point((int)(b.X + b.Width / 2), (int)(b.Y + b.Height / 2)));
            if (!Word.Until(() => !Win.IsWindow(dialog) || !Win.IsWindowVisible(dialog), 6000)) throw new Exception("Options did not close");
            return true;
        }

        // ================= Hebrew Office, scaling =================

        static void SetUi(string tag, int id)
        {
            using (var k = Registry.CurrentUser.CreateSubKey(OfficeCommon + @"\LanguageResources"))
            { k.SetValue("UILanguageTag", tag); k.SetValue("UILanguage", id, RegistryValueKind.DWord); k.DeleteValue("FollowSystemUI", false); k.SetValue("FollowSystemUILanguage", 0, RegistryValueKind.DWord); }
            using (var k = Registry.CurrentUser.CreateSubKey(OfficeCommon.Replace("Microsoft\\Office", "Policies\\Microsoft\\Office") + @"\LanguageResources"))
            { k.SetValue("UILanguageTag", tag); k.SetValue("UILanguage", id, RegistryValueKind.DWord); }
        }
        static void ShowLanguageKeys(string when)
        {
            foreach (var root in new[] { Registry.CurrentUser, Registry.LocalMachine })
                foreach (var path in new[] { OfficeCommon + @"\LanguageResources", OfficeCommon + @"\LanguageResources\EnabledEditingLanguages", @"SOFTWARE\Microsoft\Office\16.0\Common\LanguageResources\InstalledUIs", @"SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Microsoft\Office\16.0\Common\LanguageResources\InstalledUIs" })
                    using (var k = root.OpenSubKey(path))
                        if (k != null) Report.Note(when + ": " + root.Name.Substring(5, 7) + " " + path.Substring(path.IndexOf("Common")) + ": " + string.Join(", ", k.GetValueNames().Select(n => n + "=" + k.GetValue(n))));
            Report.Note(when + ": Hebrew files: " + string.Join(", ", Directory.GetDirectories(Path.GetDirectoryName(Word.Exe())).Select(Path.GetFileName).Where(d => int.TryParse(d, out _))));
        }

        static void Rtl()
        {
            SetUi("he-IL", 1037);
            Report.Begin("Hebrew Office"); ShowLanguageKeys("before");
            InWord("Hebrew Office", () => Step("rtl", () =>
            {
                int ui = Word.Try(() => (int)_w.App.LanguageSettings.LanguageID(2));
                if (ui != 1037) { ShowLanguageKeys("after the start"); Report.Shot("not-hebrew"); Report.Skip("right to left", "Word's own language stayed " + ui + ": the Hebrew language is not installed or not taken"); return; }
                _rtl = true;
                Word.Try(() => (long)_w.AddIn(StockId).Show(2, 420));
                Open(); var o = Docked("Hebrew");
                Report.Shot("window");
                Verify("Hebrew", o, Stock());
                OpenMenu("Hebrew", o.SelectorPoint(true)); Report.Shot("menu"); Win.Key(0x1B); Thread.Sleep(500);
                var before = Tops();
                Win.Click(Pane.Mid(Bar("Hebrew pop-out").Box(1, true)));
                var win = NewTop(before, IsPopOut, 6000);
                Report.Check("Hebrew: pop-out", win != IntPtr.Zero);
                Thread.Sleep(800); Report.Shot("popped-out");
                if (win != IntPtr.Zero) { var c = Win.Client(win); float z = Win.Scale(win); Win.Click(new Point(c.Left + (int)(3.5 * 46 * z), c.Top + (int)(16 * z))); }
                Win.Click(Pane.Mid(Bar("Hebrew back in").Box(3, true)));
                Report.Check("Hebrew: hide", Bars(0).Count == 0);
                Open();
                Win.Click(Pane.Mid(Bar("Hebrew shown again").Box(4, true)));
                Report.Check("Hebrew: close", Bars(0).Count == 0);
            }));
            _rtl = false;
            SetUi("en-us", 1033);
        }

        static void Scaling()
        {
            Report.Begin("scaling");
            var big = Win.Resolutions().LastOrDefault(s => s.Width >= 2560 && s.Width <= 3840 && s.Height >= 1440);
            if (!big.IsEmpty) Report.Note("larger screen " + Win.SetResolution(big.Width, big.Height));
            var allowed = Win.AllowedScales(out var why);
            Report.Note("scalings offered: " + string.Join(" ", allowed) + " " + why);
            foreach (int percent in new[] { 150, 175, 200 })
            {
                string no = Win.SetScale(percent);
                if (no != null || Win.ScreenScale() != percent) { Report.Begin("scale " + percent + "%"); Report.Skip("scale " + percent + "%", no ?? "the screen stayed at " + Win.ScreenScale() + "%"); continue; }
                InWord("scale " + percent + "%", () => Step("scale", () =>
                {
                    Word.Try(() => (long)_w.AddIn(StockId).Show(0, 420));
                    Open(); var o = Docked(percent + "%"); Report.Shot("window");
                    Verify(percent + "%", o, Stock());
                    OpenMenu(percent + "%", o.SelectorPoint(_rtl)); Report.Shot("menu"); Win.Key(0x1B); Thread.Sleep(500);
                    var before = Tops();
                    Win.Click(Pane.Mid(Bar(percent + "% pop-out").Box(1, _rtl)));
                    var win = NewTop(before, IsPopOut, 6000);
                    Report.Check(percent + "%: pop-out", win != IntPtr.Zero); Thread.Sleep(800); Report.Shot("popped-out");
                    if (win != IntPtr.Zero) { var c = Win.Client(win); float z = Win.Scale(win); Win.Click(new Point(c.Right - (int)(3.5 * 46 * z), c.Top + (int)(16 * z))); }
                    Win.Click(Pane.Mid(Bar(percent + "% back in").Box(3, _rtl)));
                    Report.Check(percent + "%: hide", Bars(0).Count == 0);
                    Open(); Verify(percent + "% shown again", Bar(percent + "% shown again"), Stock());
                }));
            }
            // the scaling changed while Word is open
            if (Win.SetScale(100) is string back) { Report.Note("back to 100%: " + back); return; }
            InWord("scale changed while open", () => Step("live scale", () =>
            {
                Word.Try(() => (long)_w.AddIn(StockId).Show(0, 420));
                Open(); Docked("100%");
                string no = Win.SetScale(150);
                if (no != null || Win.ScreenScale() != 150) { Report.Skip("scale changed while open", no ?? "the screen stayed at " + Win.ScreenScale() + "%"); return; }
                Thread.Sleep(3000); _w.Activate(_w.Frame); Report.Shot("150-live");
                Verify("150% live", Bar("150% live"), Stock());
                Win.SetScale(100); Thread.Sleep(3000); _w.Activate(_w.Frame);
                Verify("back to 100%", Bar("back to 100%"), Stock());
            }));
            Win.SetScale(100);
        }

        // ================= what went wrong unseen =================

        static void LogErrors(DateTime began)
        {
            var log = Word.Log();
            File.WriteAllLines(Path.Combine(Report.Folder, "side-panes.log"), log);
            string home = Path.GetDirectoryName(Path.GetDirectoryName(Word.LogFile));
            Report.Note("in the add-in's folder: " + string.Join(", ", Directory.GetFileSystemEntries(home).Select(Path.GetFileName)));
            if (Directory.Exists(Path.Combine(home, "logs"))) foreach (var f in Directory.GetFiles(Path.Combine(home, "logs"))) File.Copy(f, Path.Combine(Report.Folder, "addin-" + Path.GetFileName(f)), true);
            Report.Check("the add-in wrote its log", log.Length > 0, Word.LogFile);
            string[] bad = { "stock pane:", "failed", "threw", "missing", "refused", "out of range", "could not", "title click:", "VisibleChanged:", "Exception" };
            var hits = log.Where(l => bad.Any(b => l.IndexOf(b, StringComparison.OrdinalIgnoreCase) >= 0)).ToList();
            Report.Check("no error and no fall back to the stock strip in the log", hits.Count == 0, hits.Count + (hits.Count > 0 ? ": " + string.Join(" / ", hits.Take(8)) : ""));
            Report.Note("log: attached " + log.Count(l => l.Contains("strip attached")) + ", built " + log.Count(l => l.Contains("strip built")) + ", destroyed " + log.Count(l => l.Contains("strip destroyed")) + ", vanished " + log.Count(l => l.Contains("strip vanished")) + ", healed " + log.Count(l => l.Contains("healed")) + "; waiting: " + string.Join(", ", log.Where(l => l.Contains("strip waiting")).Select(l => l.Substring(l.IndexOf("waiting: ") + 9)).GroupBy(x => x).Select(g => g.Key + " x" + g.Count())));
        }

        static void Events(DateTime began)
        {
            try
            {
                using (var log = new EventLog("Application"))
                {
                    var hits = log.Entries.Cast<EventLogEntry>().Where(e => e.TimeGenerated >= began && (e.Source == "Application Error" || e.Source == "Application Hang" || e.Source == ".NET Runtime" || e.Source.StartsWith("VSTO")) && e.Message.IndexOf("WINWORD", StringComparison.OrdinalIgnoreCase) >= 0).ToList();
                    Report.Check("no crash or hang of Word in Windows' event log", hits.Count == 0, string.Join(" / ", hits.Take(3).Select(e => e.Source + ": " + e.Message.Substring(0, Math.Min(400, e.Message.Length)))));
                }
            }
            catch (Exception ex) { Report.Skip("Windows' event log", ex.Message); }
        }
    }
}
