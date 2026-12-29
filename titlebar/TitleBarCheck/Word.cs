using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using Microsoft.Win32;

namespace TitleBarCheck
{
    /// <summary>A Word started as a user starts it (not through automation), and what the test asks it.</summary>
    sealed class Word
    {
        public int Pid;
        public dynamic App;
        public IntPtr Frame;                                       // its first document window
        public static readonly string LogFile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"KleiKodesh\logs\side-panes.log");

        public static string Exe()
        {
            foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                using (var k = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view).OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe"))
                    if (k?.GetValue("") is string s && File.Exists(s.Trim('"'))) return s.Trim('"');
            foreach (var root in new[] { @"C:\Program Files", @"C:\Program Files (x86)" })
            {
                string f = root + @"\Microsoft Office\root\Office16\WINWORD.EXE";
                if (File.Exists(f)) return f;
            }
            throw new Exception("WINWORD.EXE not found");
        }

        public static bool Until(Func<bool> f, int ms, int step = 100)
        {
            var w = Stopwatch.StartNew();
            do { try { if (f()) return true; } catch { } Thread.Sleep(step); } while (w.ElapsedMilliseconds < ms);
            return false;
        }
        /// <summary>A busy Word refuses calls from outside: asked again for a while.</summary>
        public static T Try<T>(Func<T> f, int ms = 15000)
        {
            var w = Stopwatch.StartNew();
            while (true)
                try { return f(); }
                catch (Exception) when (w.ElapsedMilliseconds < ms) { Thread.Sleep(200); }
        }
        public static void Try(Action f, int ms = 15000) => Try(() => { f(); return 0; }, ms);

        public static Word Start()
        {
            var before = new HashSet<int>(Process.GetProcessesByName("WINWORD").Select(p => p.Id));
            Process.Start(new ProcessStartInfo(Exe(), "/q /w") { UseShellExecute = false });
            var word = new Word();
            Until(() => (word.Pid = Process.GetProcessesByName("WINWORD").Where(p => !before.Contains(p.Id)).Select(p => p.Id).FirstOrDefault()) != 0, 20000);
            if (word.Pid == 0) throw new Exception("Word did not start");
            Watch.Begin(word.Pid);
            var watch = Stopwatch.StartNew();
            bool up = Until(() =>
            {
                word.Dismiss();
                word.Frame = Win.Tops(word.Pid).FirstOrDefault(h => Win.Class(h) == "OpusApp");
                if (word.Frame == IntPtr.Zero) return false;
                var doc = Win.Descendants(word.Frame).FirstOrDefault(h => Win.Class(h) == "_WwG");
                if (doc == IntPtr.Zero) return false;
                dynamic window = Win.NativeObject(doc);
                if (window == null) return false;
                word.App = window.Application;
                return word.App.Documents.Count > 0;
            }, 90000, 500);
            if (!up) { Report.Shot("word-not-up"); throw new Exception("no document window in 90 s; windows: " + string.Join("; ", Win.Tops(word.Pid).Select(Win.Describe))); }
            Report.Note("Word up in " + watch.ElapsedMilliseconds + " ms, build " + Try(() => (string)word.App.Build) + ", UI language " + Try(() => (int)word.App.LanguageSettings.LanguageID(2)));
            Thread.Sleep(2500);
            word.Dismiss();
            word.Maximize();
            return word;
        }

        public void Maximize(IntPtr h = default)
        {
            h = h == default ? Frame : h;
            Win.ShowWindow(h, 3); Activate(h);
        }
        public void Activate(IntPtr h)
        {
            Win.SetForegroundWindow(h);
            if (!Until(() => Win.GetForegroundWindow() == h, 1500)) { Win.ShowWindow(h, 6); Win.ShowWindow(h, 3); Win.SetForegroundWindow(h); }
            Thread.Sleep(400);
        }

        readonly HashSet<string> _told = new HashSet<string>();
        /// <summary>Closes Office's own dialogs (activation, privacy, sign-in) as Escape / X would; says which came.</summary>
        public int Dismiss()
        {
            int n = 0;
            foreach (var h in Win.Tops(Pid))
            {
                string c = Win.Class(h);
                if (c != "NUIDialog" && c != "#32770" && !c.StartsWith("bosa_sdm")) continue;
                if (_told.Add(c + Win.Text(h))) { Report.Note("dialog closed: " + Win.Describe(h)); Report.Shot("dialog"); }
                Win.PostMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero);
                n++; Thread.Sleep(500);
                if (Win.IsWindow(h) && Win.IsWindowVisible(h)) { Win.SetForegroundWindow(h); Win.Key(0x1B); Thread.Sleep(400); }
            }
            return n;
        }

        public dynamic AddIn(string id) => Try(() => { dynamic o = App.COMAddIns.Item(id).Object; if (o == null) throw new Exception(id + " has no object"); return o; });
        public string AddIns()
        {
            var all = new List<string>();
            foreach (dynamic a in App.COMAddIns) all.Add((string)a.ProgId + "=" + ((bool)a.Connect ? "on" : "off"));
            return string.Join(", ", all);
        }

        /// <summary>Closed by its windows' X, as a user does. True when the process is gone in time.</summary>
        public bool Quit(out long ms)
        {
            var w = Stopwatch.StartNew();
            try { foreach (dynamic d in App.Documents) d.Saved = true; } catch { }
            App = null; GC.Collect(); GC.WaitForPendingFinalizers();
            foreach (var h in Win.Tops(Pid).Where(h => Win.Class(h) == "OpusApp")) Win.PostMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero);
            bool gone = Until(() => { Dismiss(); return Process.GetProcessesByName("WINWORD").All(p => p.Id != Pid); }, 30000, 250);
            ms = w.ElapsedMilliseconds;
            if (!gone) { Report.Shot("word-still-open"); Kill(); }
            return gone;
        }
        public void Kill() { try { Process.GetProcessById(Pid).Kill(); } catch { } Thread.Sleep(1500); }

        // ── side-panes.log of the add-in ──
        public static string[] Log()
        {
            if (!File.Exists(LogFile)) return new string[0];
            using (var f = new FileStream(LogFile, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var r = new StreamReader(f)) return r.ReadToEnd().Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
        }
    }
}
