using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text;

namespace TitleBarCheck
{
    /// <summary>One line per check in results.txt (state|part|check|detail), the same live in the log, pictures beside it.</summary>
    static class Report
    {
        public static string Folder;
        static readonly List<string> Lines = new List<string>();
        static int _shot;
        public static int Failures;
        public static string Part = "";
        /// <summary>The test had to lift our bar over Office's title: every later line of this Word session says so.</summary>
        public static bool Lifted;

        static string Flat(string s) => (s ?? "").Replace("\r", "").Replace("\n", " / ").Replace("|", "!");
        static void Add(string state, string name, string detail)
        {
            if (Lifted && state != "NOTE") detail = "[bar put right by the test] " + detail;
            lock (Lines)
            {
                Lines.Add(state + "|" + Flat(Part) + "|" + Flat(name) + "|" + Flat(detail));
                File.WriteAllLines(Path.Combine(Folder, "results.txt"), Lines, new UTF8Encoding(false));
            }
            if (state != "PASS") Watch.Save();
            Console.WriteLine((state == "NOTE" ? "    ." : state) + " " + (Part == "" ? "" : "[" + Part + "] ") + name + (string.IsNullOrEmpty(detail) ? "" : ": " + detail));
        }
        public static bool Check(string name, bool ok, string detail = "") { Watch.Say((ok ? "pass " : "FAIL ") + name); if (!ok) Failures++; Add(ok ? "PASS" : "FAIL", name, detail); return ok; }
        public static void Skip(string name, string why) => Add("SKIP", name, why);
        public static void Note(string text) => Add("NOTE", text, "");
        public static void Begin(string part) { Part = part; Lifted = false; Console.WriteLine(); Console.WriteLine("=== " + part); }

        public static void Shot(string name, Rectangle? area = null)
        {
            try
            {
                using (var b = Win.Shot(area ?? Win.Screen)) Save(b, name);
            }
            catch (Exception ex) { Note("no picture " + name + ": " + ex.Message); }
        }
        public static void Save(Bitmap b, string name)
        {
            string safe = (Part + "-" + name).ToLowerInvariant();
            foreach (char c in Path.GetInvalidFileNameChars()) safe = safe.Replace(c, '-');
            b.Save(Path.Combine(Folder, (++_shot).ToString("000") + "-" + safe.Replace(' ', '-').Replace('%', '-') + ".png"));
        }
    }
}
