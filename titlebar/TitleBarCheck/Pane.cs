using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Linq;
using System.Runtime.InteropServices;

namespace TitleBarCheck
{
    /// <summary>A task pane's title area on the screen: Office's strip window, the pane below it and, on ours, our bar.</summary>
    sealed class Pane
    {
        public IntPtr Strip, Work, Bar;                            // Bar: zero on a stock pane
        public Rectangle StripR, WorkR, BarR;
        public float S;
        public IntPtr Root => Win.Root(Strip);
        /// <summary>The title area over the pane, as wide as it.</summary>
        public Rectangle Title => Rectangle.FromLTRB(WorkR.Left, StripR.Top, WorkR.Right, WorkR.Top);
        public int Px(double dip) => (int)Math.Round(dip * S);

        static bool Forms(IntPtr h) => Win.Class(h).StartsWith("WindowsForms10");

        /// <summary>Our bars: a WinForms window directly inside an Office window, at title height, with the pane right below it.</summary>
        public static List<Pane> Ours(int pid)
        {
            var found = new List<Pane>();
            foreach (var top in Win.Tops(pid))
            {
                if (Forms(top)) continue;
                foreach (var h in Win.Descendants(top))
                {
                    if (!Forms(h) || !Win.IsWindowVisible(h)) continue;
                    var strip = Win.Parent(h);
                    if (Forms(strip)) continue;
                    float s = Win.Scale(h);
                    var r = Win.Rect(h);
                    if (r.Height > 90 * s || r.Height < 10) continue;
                    var below = Win.Descendants(strip).Where(c => c != h && Win.Parent(c) == strip && Win.IsWindowVisible(c) && Win.Rect(c).Top >= r.Top + r.Height / 2)
                        .OrderByDescending(c => Win.Rect(c).Width * (long)Win.Rect(c).Height).FirstOrDefault();
                    if (below == IntPtr.Zero) continue;
                    found.Add(new Pane { Bar = h, Strip = strip, Work = below, S = s }.Read());
                }
            }
            return found;
        }

        /// <summary>A stock pane from its content's window: the same walk up as the add-in makes.</summary>
        public static Pane Stock(IntPtr content)
        {
            if (content == IntPtr.Zero || !Win.IsWindowVisible(content)) return null;
            float s = Win.Scale(content);
            for (IntPtr child = content, h = Win.Parent(content); h != IntPtr.Zero && Win.Class(h) != "OpusApp"; child = h, h = Win.Parent(h))
            {
                var c = Win.Rect(child); var p = Win.Rect(h);
                if (p.Contains((c.Left + c.Right) / 2, c.Top - (int)(8 * s)) && p.Top >= c.Top - 90 * s) return new Pane { Strip = h, Work = child, S = s }.Read();
            }
            return null;
        }

        public Pane Read()
        {
            StripR = Win.Rect(Strip); WorkR = Win.Rect(Work); BarR = Bar == IntPtr.Zero ? Rectangle.Empty : Win.Rect(Bar);
            return this;
        }

        // where OfficeTitleStrip.Relayout puts its parts: 1 pop-out, 3 hide, 4 close
        public Rectangle Box(int part, bool rtl)
        {
            int i = part == 4 ? 0 : part == 1 ? 1 : 2, box = Px(32), tall = Math.Min(BarR.Height, box), step = Px(40), top = BarR.Bottom - tall;
            return rtl ? new Rectangle(BarR.Left + i * step, top, box, tall) : new Rectangle(BarR.Right - box - i * step, top, box, tall);
        }
        public static Point Mid(Rectangle r) => new Point(r.Left + r.Width / 2, r.Top + r.Height / 2);
        public Point SelectorPoint(bool rtl) => rtl ? new Point(BarR.Right - Px(28), BarR.Bottom - Px(16)) : new Point(BarR.Left + Px(28), BarR.Bottom - Px(16));
        /// <summary>The empty part beside the hide button: 6 dip that stay empty also on a narrow pane, where the selector fills the rest.</summary>
        public Point Empty(bool rtl) { var hide = Box(3, rtl); return new Point(rtl ? hide.Right + Px(3) : hide.Left - Px(3), BarR.Bottom - Px(16)); }
    }

    /// <summary>The pixels of a screen part, by screen coordinates.</summary>
    sealed class Pixels
    {
        public readonly Rectangle Area;
        readonly int[] _p;
        public Pixels(Rectangle area)
        {
            area.Intersect(Win.Screen); Area = area;
            using (var b = Win.Shot(area)) _p = Read(b);
        }
        public Pixels(Bitmap b, Point at) { Area = new Rectangle(at, b.Size); _p = Read(b); }
        /// <summary>How much of r has this colour, in percent.</summary>
        public int Share(Rectangle r, int colour) { r.Intersect(Area); if (r.Width < 1 || r.Height < 1) return -1; int n = 0; for (int y = r.Top; y < r.Bottom; y++) for (int x = r.Left; x < r.Right; x++) if (Diff(At(x, y), colour) < 8) n++; return n * 100 / (r.Width * r.Height); }
        static int[] Read(Bitmap b)
        {
            {
                var p = new int[b.Width * b.Height];
                var d = b.LockBits(new Rectangle(0, 0, b.Width, b.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppRgb);
                Marshal.Copy(d.Scan0, p, 0, p.Length); b.UnlockBits(d); return p;
            }
        }
        public int At(int x, int y) => _p[(y - Area.Top) * Area.Width + (x - Area.Left)] & 0xFFFFFF;
        public static int Diff(int a, int b) => Math.Max(Math.Abs((a >> 16 & 255) - (b >> 16 & 255)), Math.Max(Math.Abs((a >> 8 & 255) - (b >> 8 & 255)), Math.Abs((a & 255) - (b & 255))));
        public static string Hex(int c) => "#" + c.ToString("X6");
        public int Common(Rectangle r)
        {
            r.Intersect(Area);
            var n = new Dictionary<int, int>();
            for (int y = r.Top; y < r.Bottom; y++) for (int x = r.Left; x < r.Right; x++) { int c = At(x, y); n.TryGetValue(c, out int k); n[c] = k + 1; }
            return n.Count == 0 ? -1 : n.OrderByDescending(k => k.Value).First().Key;
        }
        /// <summary>Pixels in r that are not the background, and the box around them.</summary>
        public int Ink(Rectangle r, int back, out Rectangle box, int tolerance = 40)
        {
            r.Intersect(Area);
            int n = 0, l = int.MaxValue, t = int.MaxValue, rr = -1, b = -1;
            for (int y = r.Top; y < r.Bottom; y++)
                for (int x = r.Left; x < r.Right; x++)
                    if (Diff(At(x, y), back) > tolerance) { n++; l = Math.Min(l, x); rr = Math.Max(rr, x); t = Math.Min(t, y); b = Math.Max(b, y); }
            box = n == 0 ? Rectangle.Empty : Rectangle.FromLTRB(l, t, rr + 1, b + 1);
            return n;
        }
        /// <summary>The separate groups of ink along r, left to right: glyphs apart by at least gap pixels.</summary>
        public List<Rectangle> Groups(Rectangle r, int back, int gap)
        {
            r.Intersect(Area);
            var all = new List<Rectangle>(); int start = -1, last = -1;
            for (int x = r.Left; x <= r.Right; x++)
            {
                bool ink = false;
                if (x < r.Right) for (int y = r.Top; y < r.Bottom && !ink; y++) ink = Diff(At(x, y), back) > 40;
                if (ink) { if (start < 0) start = x; last = x; }
                else if (start >= 0 && (x - last > gap || x == r.Right)) { Ink(Rectangle.FromLTRB(start, r.Top, last + 1, r.Bottom), back, out var b); all.Add(b); start = -1; }
            }
            return all;
        }
    }
}
