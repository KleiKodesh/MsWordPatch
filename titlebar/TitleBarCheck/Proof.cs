using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Threading;

namespace TitleBarCheck
{
    static partial class Program
    {
        /// <summary>
        /// Part "proof": why our bar is not seen, each claim by itself. First on a stock pane with a plain magenta window made as our bar is
        /// made (so nothing of our add-in is in it), then on our own bar. Results are notes "proof: ..."; nothing here is a pass or a fail.
        /// </summary>
        static class Proof
        {
            const int Magenta = 0xFF00FF;
            static void Say(string s) => Report.Note("proof: " + s);

            public static void Run() => InWord("proof", () =>
            {
                Step("proof on a stock pane", OnStock);
                Step("proof on our bar", OnOurs);
            });

            /// <summary>Part "click": why a double click on our bar's empty part does not dock a floating pane, and whether telling Office's window does.</summary>
            public static void Clicks() => InWord("click", () =>
            {
                dynamic add = Word.Try(() => (object)_w.AddIn(StockId));
                var middle = new Point(Win.Screen.Width / 2, Win.Screen.Height / 2);
                Point Blank(Pane p) => new Point(p.WorkR.Left + p.WorkR.Width / 2, p.WorkR.Top - p.Px(14));
                string Hear(Action act) { Word.Try(() => { add.Listen(); return 0; }); act(); Thread.Sleep(1500); return Word.Try(() => (string)add.Heard()); }
                for (int i = 0; i < 2; i++)
                    Step("double click on our bar", () =>
                    {
                        if (i == 0) Open();
                        var o = Bars(1, default, 20000).Single();
                        if (!Floats(o)) { Win.Drag(o.Empty(_rtl), middle); Thread.Sleep(1200); o = Bars(1).Single(); }
                        if (!Floats(o)) { Say("double click on our bar: our pane does not float"); return; }
                        var at = o.Empty(_rtl); string boxes = "bar " + o.BarR + ", hide " + o.Box(3, _rtl);
                        string heard = Hear(() => Win.DoubleClick(at));
                        o = Bars(1).Single();
                        Say("double click on our bar: docks " + !Floats(o) + ", at " + at + ", " + boxes + "; " + heard);
                        foreach (var way in new[] { "no piece over it", "no piece over it", "a piece that lets the mouse through", "a piece that lets the mouse through", "told by a message" })
                    Step("double click, " + way, () =>
                    {
                        Word.Try(() => (long)add.Show(0, 420)); Thread.Sleep(1500);
                        var s = Stock(); if (!Floats(s)) { Win.Drag(Blank(s), middle); Thread.Sleep(1200); s = Stock(); }
                        if (s == null || !Floats(s)) { Say("double click, " + way + ": the stock pane does not float"); return; }
                        var at = Blank(s);
                        if (way.StartsWith("a piece"))
                        {
                            var h = (IntPtr)Word.Try(() => (long)add.PutPiece(s.Strip.ToInt64(), s.WorkR.Left, s.StripR.Top + 6, s.WorkR.Width, s.WorkR.Top - s.StripR.Top - 6));
                            Word.Try(() => { add.PieceLetsThrough(true); return 0; }); Win.ToFront(h); Thread.Sleep(300);
                        }
                        long place = 0; var under = Win.At(at);
                        string heard = Hear(() => { if (way.StartsWith("told")) place = Word.Try(() => (long)add.TellDouble(under.ToInt64(), at.X, at.Y)); else Win.DoubleClick(at); });
                        s = Stock();
                        Say("double click, " + way + ": docks " + (s != null && !Floats(s)) + ", at " + at + " window " + Win.Class(under) + " place " + place + "; " + heard);
                        Word.Try(() => { add.RemovePiece(); return 0; });
                    });
            });
            });

            static int Ink(Pixels p) => p.Ink(p.Area, p.Common(p.Area), out _);
            static Pixels Painted(IntPtr h) { using (var b = Win.Painted(h)) return new Pixels(b, Win.Client(h).Location); }

            static void OnStock()
            {
                dynamic add = Word.Try(() => (object)_w.AddIn(StockId));
                Word.Try(() => (long)add.Show(0, 420)); Thread.Sleep(1500);
                var s = Stock(); if (s == null) throw new Exception("no stock pane");
                Say("windows of a stock pane's strip, front first: " + Win.Children(s.Strip));
                var host = OfficesTitle(s); var title = host == IntPtr.Zero ? IntPtr.Zero : Win.Inside(host).FirstOrDefault();
                Say("Office's title is a window of its own: " + (host != IntPtr.Zero));
                Say("drawing libraries in Word: " + string.Join(", ", Process.GetProcessById(_w.Pid).Modules.Cast<ProcessModule>().Select(m => m.ModuleName.ToLowerInvariant()).Where(m => m == "dcomp.dll" || m == "dxgi.dll" || m == "d3d11.dll" || m == "d2d1.dll").Distinct()));

                // 1. Is Office's title in the surface all of Word's ordinary windows share, or laid over it?
                Park();
                var area = new Rectangle(s.WorkR.Left, s.WorkR.Top - s.Px(28), s.WorkR.Width, s.Px(28));
                int screen = Ink(new Pixels(area));
                Say("ink of the title on the screen: " + screen + " px");
                if (title != IntPtr.Zero) Say("ink of the title in what its window painted into the shared surface: " + Ink(Painted(title)) + " px");
                else { var p = Painted(s.Strip); int back = p.Common(area); Say("ink of the title in what the strip painted into the shared surface: " + p.Ink(area, back, out _) + " px"); }

                // 2. Windows' own answer: does the title's window have a composition layer?
                Say("layer question tried on a window of ours: " + Word.Try(() => (string)add.LayerControl()));
                if (title != IntPtr.Zero) { Say("layer of Office's title window: " + Word.Try(() => (string)add.Layer(title.ToInt64()))); Say("layer of its host: " + Word.Try(() => (string)add.Layer(host.ToInt64()))); }
                Say("layer of the strip: " + Word.Try(() => (string)add.Layer(s.Strip.ToInt64())));

                // 3. A plain window over the title, four ways, three times each
                int side = s.WorkR.Left - s.StripR.Left, top = s.StripR.Top + Math.Min(side, (s.WorkR.Top - s.StripR.Top) / 4);
                for (int round = 1; round <= 3; round++)
                {
                    var h = (IntPtr)Word.Try(() => (long)add.PutPiece(s.Strip.ToInt64(), s.WorkR.Left, top, s.WorkR.Width, s.WorkR.Top - top));
                    Thread.Sleep(500); Tell(round, "as made", s, h, host);
                    Win.ToFront(h); Win.Redraw(h); Thread.Sleep(500); Tell(round, "moved to the front", s, h, host);
                    Win.Layered(h, true); Win.Redraw(h); Thread.Sleep(500); Tell(round, "in front, with a layer of its own", s, h, host);
                    if (round == 1) Report.Shot("piece-layered");
                    Win.Layered(h, false); Win.Redraw(h); Thread.Sleep(500); Tell(round, "in front, its layer taken away again", s, h, host);
                    if (round == 1) Report.Shot("piece-plain");
                    if (host != IntPtr.Zero)
                    {
                        Win.ShowWindow(host, 0); Win.Redraw(h); Thread.Sleep(500); Tell(round, "in front, Office's title hidden", s, h, host);
                        Win.ShowWindow(host, 8); Thread.Sleep(500); Tell(round, "in front, Office's title shown again", s, h, host);
                    }
                    Word.Try(() => { add.RemovePiece(); return 0; }); Thread.Sleep(500);
                    Say("round " + round + ": the piece away: ink of the title " + Ink(new Pixels(area)) + " px (was " + screen + ")");
                }
            }

            static void Tell(int round, string how, Pane s, IntPtr h, IntPtr host)
            {
                var r = Win.Rect(h); r.Intersect(Rectangle.Inflate(r, -2, -2));
                var order = Win.Inside(s.Strip).Where(Win.IsWindowVisible).ToList();
                string place = host == IntPtr.Zero || !order.Contains(host) ? "no title window beside it" : order.IndexOf(h) < order.IndexOf(host) ? "over Office's title" : "under Office's title";
                Say("round " + round + ", plain window " + how + ": " + place + ", mouse " + (Win.At(Pane.Mid(r)) == h) + ", on the screen " + new Pixels(r).Share(r, Magenta) + "%, in the shared surface " + Painted(h).Share(r, Magenta) + "%");
            }

            static void OnOurs()
            {
                for (int round = 1; round <= 10; round++)
                {
                    Open(); var all = Bars(1, default, 20000); if (all.Count != 1) throw new Exception("our bar: " + all.Count);
                    var o = all[0]; Park();
                    var host = OfficesTitle(o);
                    foreach (var trial in host == IntPtr.Zero ? new[] { "", "front", "layered" } : new[] { "", "front", "layered", "hidden" })
                    {
                        if (trial != "") Apply(o, trial);
                        Thread.Sleep(500);
                        var order = Win.Inside(o.Strip).Where(Win.IsWindowVisible).ToList();
                        var px = Painted(o.Bar); var hide = o.Box(3, _rtl); hide.Intersect(o.BarR);
                        Say("round " + round + ", our bar " + (trial == "" ? "as the add-in made it" : trial) + ": " + (host == IntPtr.Zero ? "no title window beside it" : !order.Contains(host) ? "Office's title hidden" : order.IndexOf(o.Bar) < order.IndexOf(host) ? "over Office's title" : "under Office's title")
                            + ", mouse " + (Win.At(Pane.Mid(o.Box(4, _rtl))) == o.Bar) + ", our hide button on the screen " + Seen(o) + ", in the shared surface " + (px.Ink(hide, px.Common(o.BarR), out _) > 5));
                        if (trial == "" && host == IntPtr.Zero && !Seen(o))
                        {   // nothing beside it and still not seen: not painted at all, or only late?
                            Report.Shot("ours-not-seen-" + round, Rectangle.Inflate(new Rectangle(o.StripR.Left, o.StripR.Top, o.StripR.Width, 100), 6, 6));
                            var t = Stopwatch.StartNew(); while (t.ElapsedMilliseconds < 5000 && !Seen(o)) Thread.Sleep(100);
                            Say("round " + round + ", our bar as the add-in made it, not seen after 0.5 s: " + (Seen(o) ? "seen " + t.ElapsedMilliseconds + " ms later by itself" : "still not seen 5 s later"));
                        }
                        if (round == 1) Report.Shot("ours-" + (trial == "" ? "as-made" : trial), Rectangle.Inflate(new Rectangle(o.StripR.Left, o.StripR.Top, o.StripR.Width, 100), 6, 6));
                        if (trial == "layered") Win.Layered(o.Bar, false);
                        if (trial == "hidden") Win.ShowWindow(host, 8);
                    }
                    // a fresh strip for the next round, as after the user's hide and show
                    Win.ToFront(o.Bar); Win.Click(Pane.Mid(o.Box(3, _rtl))); Bars(0);
                }
            }
        }
    }
}
