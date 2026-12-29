using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace TitleBarCheck
{
    /// <summary>
    /// Writes down when Word makes, shows and reorders the windows of a pane's title (Windows tells it, in order): is Office's
    /// title window made before or after our bar, and what brings it over ours again? All of it goes to windows.log.
    /// </summary>
    static class Watch
    {
        delegate void Proc(IntPtr hook, uint e, IntPtr h, int obj, int child, uint thread, uint time);
        [DllImport("user32.dll")] static extern IntPtr SetWinEventHook(uint min, uint max, IntPtr module, Proc proc, uint pid, uint thread, uint flags);

        static readonly List<string> Lines = new List<string>();
        static readonly Dictionary<IntPtr, string> Front = new Dictionary<IntPtr, string>();
        static readonly Dictionary<IntPtr, string> Known = new Dictionary<IntPtr, string>();
        static Proc _keep;
        static uint _start;
        static int _pid;

        public static void Begin(int pid)
        {
            _pid = pid;
            if (_keep != null) { Say("Word process " + pid); return; }
            _start = (uint)Environment.TickCount; _keep = On;
            Say("Word process " + pid);
            var t = new Thread(() => { SetWinEventHook(0x8000 /*CREATE*/, 0x8004 /*REORDER*/, IntPtr.Zero, _keep, 0, 0, 0 /*OUTOFCONTEXT*/); Application.Run(); }) { IsBackground = true };
            t.SetApartmentState(ApartmentState.STA); t.Start();
        }
        /// <summary>A line of the test's own among them: what it did just now.</summary>
        public static void Say(string what) => Add((uint)Environment.TickCount, "---- " + what);
        static void Add(uint time, string line)
        {
            lock (Lines) { Lines.Add((time - _start).ToString().PadLeft(8) + " " + line); }
        }

        static bool Ours(string c) => c.StartsWith("WindowsForms10");
        static bool Title(string c) => c == "NetUINativeHWNDHost" || c == "NetUIHWND";
        static void On(IntPtr hook, uint e, IntPtr h, int obj, int child, uint thread, uint time)
        {
            try
            {
                if (e == 0x8004 ? obj != -4 /*OBJID_CLIENT*/ && obj != 0 : obj != 0 || child != 0) return;   // windows only, not things inside them
                if (h == IntPtr.Zero) return;
                if (e == 0x8001) { lock (Known) if (Known.TryGetValue(h, out var was)) { Known.Remove(h); Add(time, "destroyed " + was); } return; }
                if (Win.Pid(h) != _pid) return;
                string c = Win.Class(h); var parent = Win.Parent(h); string p = parent == IntPtr.Zero ? "" : Win.Class(parent);
                if (e != 0x8004)
                {
                    if (!(c == "MsoCommandBar" || c == "MsoWorkPane" || (Ours(c) || Title(c)) && p == "MsoCommandBar")) return;
                    string it = c + " 0x" + h.ToInt64().ToString("X") + " in " + p + " 0x" + parent.ToInt64().ToString("X");
                    lock (Known) Known[h] = it;
                    Add(time, (e == 0x8000 ? "created " : e == 0x8002 ? "shown " : "hidden ") + it + " " + Win.Rect(h));
                }
                // which of ours and Office's title is in front, in every strip that holds a bar of ours
                var strip = c == "MsoCommandBar" ? h : p == "MsoCommandBar" ? parent : IntPtr.Zero;
                if (strip == IntPtr.Zero) return;
                var order = Win.Inside(strip).Where(Win.IsWindowVisible).Select(w => (w, k: Win.Class(w))).Where(w => Ours(w.k) || Title(w.k)).ToList();
                if (!order.Any(w => Ours(w.k))) return;
                string now = string.Join(" > ", order.Select(w => (Ours(w.k) ? "OUR BAR" : w.k) + " 0x" + w.w.ToInt64().ToString("X")));
                if (Front.TryGetValue(strip, out var last) && last == now) return;
                Front[strip] = now; Add(time, "front first in 0x" + strip.ToInt64().ToString("X") + ": " + now);
            }
            catch (Exception ex) { Add(time, "watch: " + ex.Message); }
        }

        /// <summary>The lines since the last call, for the report; all of them go to windows.log.</summary>
        static int _told;
        public static string Since(int most)
        {
            lock (Lines) { var now = Lines.Skip(_told).ToList(); _told = Lines.Count; return string.Join("; ", now.Skip(Math.Max(0, now.Count - most)).Select(l => l.Trim())); }
        }
        public static void Save() { lock (Lines) File.WriteAllLines(Path.Combine(Report.Folder, "windows.log"), Lines); }
    }
}
