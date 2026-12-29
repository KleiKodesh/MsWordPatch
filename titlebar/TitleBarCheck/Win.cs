using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

namespace TitleBarCheck
{
    /// <summary>What Windows says about windows, a real mouse and keyboard (SendInput), the screen's size and scaling.</summary>
    static class Win
    {
        [StructLayout(LayoutKind.Sequential)] struct RECT { public int L, T, R, B; }
        [StructLayout(LayoutKind.Sequential)] struct MOUSEINPUT { public int dx, dy; public uint data, flags, time; public IntPtr extra; }
        [StructLayout(LayoutKind.Sequential)] struct KEYBDINPUT { public ushort vk, scan; public uint flags, time; public IntPtr extra; }
        [StructLayout(LayoutKind.Explicit)] struct INPUTUNION { [FieldOffset(0)] public MOUSEINPUT mouse; [FieldOffset(0)] public KEYBDINPUT key; }
        [StructLayout(LayoutKind.Sequential)] struct INPUT { public uint type; public INPUTUNION u; }

        delegate bool EnumProc(IntPtr h, IntPtr l);
        [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc p, IntPtr l);
        [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr h, EnumProc p, IntPtr l);
        [DllImport("user32.dll", SetLastError = true)] static extern uint SendInput(uint count, INPUT[] inputs, int size);
        [DllImport("user32.dll")] static extern bool GetCursorPos(out Point p);
        [DllImport("user32.dll")] static extern bool SetCursorPos(int x, int y);
        [DllImport("user32.dll")] static extern int GetSystemMetrics(int index);
        [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
        [DllImport("user32.dll")] static extern IntPtr WindowFromPoint(Point p);
        [DllImport("user32.dll")] public static extern IntPtr GetDesktopWindow();
        [DllImport("user32.dll")] static extern bool GetClientRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] static extern bool ClientToScreen(IntPtr h, ref Point p);
        [DllImport("user32.dll", EntryPoint = "GetAncestor")] static extern IntPtr Ancestor(IntPtr h, uint flags);
        [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
        [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
        [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] public static extern uint GetDpiForWindow(IntPtr h);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int max);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int max);
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
        [DllImport("user32.dll", EntryPoint = "GetWindowLong")] static extern int GetWindowLong(IntPtr h, int i);
        [DllImport("user32.dll")] static extern IntPtr GetWindow(IntPtr h, uint cmd);
        [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h, uint id, ref Guid iid, [MarshalAs(UnmanagedType.IDispatch)] out object o);

        // ── windows ──
        /// <summary>The real parent, never an owner; zero for a top-level window.</summary>
        public static IntPtr Parent(IntPtr h) { var p = Ancestor(h, 1); return p == GetDesktopWindow() ? IntPtr.Zero : p; }
        public static IntPtr Root(IntPtr h) => Ancestor(h, 2);
        public static IntPtr Owner(IntPtr h) => GetWindow(h, 4);
        public static int Style(IntPtr h) => GetWindowLong(h, -16);
        public static int ExStyle(IntPtr h) => GetWindowLong(h, -20);
        public static Rectangle Rect(IntPtr h) { GetWindowRect(h, out var r); return Rectangle.FromLTRB(r.L, r.T, r.R, r.B); }
        public static Rectangle Client(IntPtr h) { GetClientRect(h, out var r); var p = Point.Empty; ClientToScreen(h, ref p); return new Rectangle(p.X, p.Y, r.R, r.B); }
        public static string Class(IntPtr h) { var s = new StringBuilder(256); GetClassName(h, s, 256); return s.ToString(); }
        public static string Text(IntPtr h) { var s = new StringBuilder(256); GetWindowText(h, s, 256); return s.ToString(); }
        public static int Pid(IntPtr h) { GetWindowThreadProcessId(h, out uint p); return (int)p; }
        public static float Scale(IntPtr h) => Math.Max(96, GetDpiForWindow(h)) / 96f;
        public static List<IntPtr> Tops(int pid)
        {
            var all = new List<IntPtr>();
            EnumWindows((h, l) => { if (Pid(h) == pid && IsWindowVisible(h)) all.Add(h); return true; }, IntPtr.Zero);
            return all;
        }
        public static List<IntPtr> AllTops() { var all = new List<IntPtr>(); EnumWindows((h, l) => { if (IsWindowVisible(h)) all.Add(h); return true; }, IntPtr.Zero); return all; }
        public static List<IntPtr> Descendants(IntPtr top)
        {
            var all = new List<IntPtr>();
            EnumChildWindows(top, (h, l) => { all.Add(h); return true; }, IntPtr.Zero);
            return all;
        }
        /// <summary>The windows directly inside one, the front one first (their own children indented by ">").</summary>
        public static string Children(IntPtr h, int depth = 3, string mark = "")
        {
            string all = "";
            for (var c = GetWindow(h, 5 /*GW_CHILD*/); c != IntPtr.Zero; c = GetWindow(c, 2 /*GW_HWNDNEXT*/))
                all += mark + Class(c) + " 0x" + c.ToInt64().ToString("X") + (IsWindowVisible(c) ? " " : " hidden ") + Rect(c) + " style " + Style(c).ToString("X8") + " ex " + ExStyle(c).ToString("X8") + "; " + (depth > 1 && !Class(c).StartsWith("WindowsForms") ? Children(c, depth - 1, mark + ">") : "");
            return all;
        }
        /// <summary>The windows directly inside one, the front one first.</summary>
        public static List<IntPtr> Inside(IntPtr h) { var all = new List<IntPtr>(); for (var c = GetWindow(h, 5); c != IntPtr.Zero && all.Count < 200; c = GetWindow(c, 2)) all.Add(c); return all; }
        public static IntPtr RootAt(Point p) => Root(WindowFromPoint(p));
        public static IntPtr At(Point p) => WindowFromPoint(p);
        public static string Describe(IntPtr h) => Class(h) + " \"" + Text(h) + "\" " + Rect(h);
        public static object NativeObject(IntPtr h)
        {
            var iid = new Guid("00020400-0000-0000-C000-000000000046");
            return AccessibleObjectFromWindow(h, 0xFFFFFFF0, ref iid, out var o) == 0 ? o : null;
        }

        // ── mouse and keyboard ──
        public static Point Cursor { get { GetCursorPos(out var p); return p; } }
        static void Send(INPUT i) { if (SendInput(1, new[] { i }, Marshal.SizeOf(typeof(INPUT))) != 1) throw new Win32Exception(Marshal.GetLastWin32Error(), "SendInput was refused"); }
        static void Mouse(uint flags, int x = 0, int y = 0) => Send(new INPUT { type = 0, u = new INPUTUNION { mouse = new MOUSEINPUT { dx = x, dy = y, flags = flags } } });
        public static void MoveTo(Point p)
        {
            int left = GetSystemMetrics(76), top = GetSystemMetrics(77), width = GetSystemMetrics(78), height = GetSystemMetrics(79);
            Mouse(0x0001 | 0x8000 | 0x4000, (int)(((p.X - left) * 65536L + 32768) / width), (int)(((p.Y - top) * 65536L + 32768) / height));
            if (Cursor != p) { SetCursorPos(p.X, p.Y); Mouse(0x0001); }
        }
        public static void Glide(Point to, int steps = 12, int stepMs = 12)
        {
            var from = Cursor;
            for (int i = 1; i <= steps; i++) { MoveTo(new Point(from.X + (to.X - from.X) * i / steps, from.Y + (to.Y - from.Y) * i / steps)); Thread.Sleep(stepMs); }
        }
        static bool _held;
        public static void Press() { Mouse(0x0002); _held = true; Thread.Sleep(90); }
        public static void Release() { if (!_held) return; Mouse(0x0004); _held = false; Thread.Sleep(50); }
        public static void Click(Point p) { Watch.Say("click at " + p.X + "," + p.Y + " " + Class(At(p))); Glide(p); Thread.Sleep(80); Press(); Release(); }
        public static void DoubleClick(Point p) { Glide(p); Thread.Sleep(80); Mouse(2); Mouse(4); Thread.Sleep(60); Mouse(2); Mouse(4); Thread.Sleep(60); }
        public static void Drag(Point from, Point to, int steps = 40)
        {
            Glide(from); Thread.Sleep(100); Press();
            Glide(new Point(from.X + Math.Sign(to.X - from.X) * 12, from.Y + Math.Sign(to.Y - from.Y) * 12), 6, 20);
            Glide(to, steps, 15); Thread.Sleep(250); Release();
        }
        public static void Key(ushort vk) { Send(new INPUT { type = 1, u = new INPUTUNION { key = new KEYBDINPUT { vk = vk } } }); Thread.Sleep(40); Send(new INPUT { type = 1, u = new INPUTUNION { key = new KEYBDINPUT { vk = vk, flags = 2 } } }); }

        // ── screen ──
        public static Rectangle Screen => new Rectangle(0, 0, GetSystemMetrics(0), GetSystemMetrics(1));
        [DllImport("user32.dll")] static extern IntPtr GetDC(IntPtr h);
        [DllImport("user32.dll")] static extern int ReleaseDC(IntPtr h, IntPtr dc);
        [DllImport("gdi32.dll")] static extern bool BitBlt(IntPtr dst, int x, int y, int w, int h, IntPtr src, int sx, int sy, int rop);
        [DllImport("user32.dll", EntryPoint = "SetWindowLong")] static extern int SetWindowLong(IntPtr h, int index, int value);
        [DllImport("user32.dll")] static extern bool SetLayeredWindowAttributes(IntPtr h, int key, byte alpha, int flags);
        [DllImport("user32.dll")] static extern bool RedrawWindow(IntPtr h, IntPtr rect, IntPtr region, int flags);
        [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int w, int ht, int flags);
        // only for the parts "proof", "layered" and "hidden"
        public static bool ToFront(IntPtr child) => SetWindowPos(child, IntPtr.Zero, 0, 0, 0, 0, 0x13 /*NOSIZE|NOMOVE|NOACTIVATE*/);
        public static bool Redraw(IntPtr h) => RedrawWindow(h, IntPtr.Zero, IntPtr.Zero, 0x0185 /*INVALIDATE|ERASE|ALLCHILDREN|UPDATENOW*/);
        public static bool Layered(IntPtr h, bool on)
        {
            int ex = ExStyle(h); SetWindowLong(h, -20, on ? ex | 0x80000 : ex & ~0x80000);
            return on ? SetLayeredWindowAttributes(h, 0, 255, 2 /*ALPHA*/) : (ExStyle(h) & 0x80000) == 0;
        }
        /// <summary>What a window has painted into the surface it shares with its top window: what the screen would show if nothing were laid over it.</summary>
        public static Bitmap Painted(IntPtr h)
        {
            var r = Client(h); var b = new Bitmap(Math.Max(1, r.Width), Math.Max(1, r.Height));
            using (var g = Graphics.FromImage(b))
            {
                IntPtr to = g.GetHdc(), from = GetDC(h);
                try { BitBlt(to, 0, 0, b.Width, b.Height, from, 0, 0, 0x00CC0020); }
                finally { ReleaseDC(h, from); g.ReleaseHdc(to); }
            }
            return b;
        }
        public static Bitmap Shot(Rectangle area)
        {
            area.Intersect(Screen);
            var b = new Bitmap(Math.Max(1, area.Width), Math.Max(1, area.Height), System.Drawing.Imaging.PixelFormat.Format32bppRgb);
            using (var g = Graphics.FromImage(b))
            {
                IntPtr to = g.GetHdc(), from = GetDC(IntPtr.Zero);
                try { BitBlt(to, 0, 0, b.Width, b.Height, from, area.X, area.Y, 0x00CC0020 | 0x40000000 /*SRCCOPY|CAPTUREBLT*/); }
                finally { ReleaseDC(IntPtr.Zero, from); g.ReleaseHdc(to); }
            }
            return b;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        struct DEVMODE
        {
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string device;
            public short specVersion, driverVersion, size, driverExtra;
            public int fields, positionX, positionY, orientation, fixedOutput;
            public short color, duplex, yResolution, ttOption, collate;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string form;
            public short logPixels;
            public int bitsPerPel, width, height, flags, frequency, icmMethod, icmIntent, mediaType, ditherType, reserved1, reserved2, panningWidth, panningHeight;
        }
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern bool EnumDisplaySettings(string device, int mode, ref DEVMODE dm);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int ChangeDisplaySettings(ref DEVMODE dm, int flags);
        static DEVMODE Mode() => new DEVMODE { size = (short)Marshal.SizeOf(typeof(DEVMODE)) };
        public static List<Size> Resolutions()
        {
            var all = new HashSet<Size>();
            var dm = Mode();
            for (int i = 0; EnumDisplaySettings(null, i, ref dm); i++) all.Add(new Size(dm.width, dm.height));
            return all.OrderBy(s => s.Width * s.Height).ToList();
        }
        public static string SetResolution(int width, int height)
        {
            var dm = Mode();
            if (!EnumDisplaySettings(null, -1, ref dm)) return "EnumDisplaySettings failed";
            if (dm.width == width && dm.height == height) return "already " + width + "x" + height;
            dm.width = width; dm.height = height; dm.fields = 0x80000 | 0x100000;
            int r = ChangeDisplaySettings(ref dm, 0);
            Thread.Sleep(1500);
            return width + "x" + height + ": result " + r + ", now " + Screen.Width + "x" + Screen.Height;
        }

        // ── scaling: the call Windows' own Settings page makes (DisplayConfig device info -3 / -4, not documented) ──
        [StructLayout(LayoutKind.Sequential)] struct LUID { public uint low; public int high; }
        [StructLayout(LayoutKind.Sequential)] struct HEADER { public int type; public int size; public LUID adapter; public uint id; }
        [StructLayout(LayoutKind.Sequential)] struct DPIGET { public HEADER h; public int min, cur, max; }
        [StructLayout(LayoutKind.Sequential)] struct DPISET { public HEADER h; public int rel; }
        [DllImport("user32.dll")] static extern int GetDisplayConfigBufferSizes(uint flags, out uint paths, out uint modes);
        [DllImport("user32.dll")] static extern int QueryDisplayConfig(uint flags, ref uint paths, [Out] byte[] path, ref uint modes, [Out] byte[] mode, IntPtr topology);
        [DllImport("user32.dll")] static extern int DisplayConfigGetDeviceInfo(ref DPIGET p);
        [DllImport("user32.dll")] static extern int DisplayConfigSetDeviceInfo(ref DPISET p);
        static readonly int[] Scales = { 100, 125, 150, 175, 200, 225, 250, 300, 350, 400, 450, 500 };
        static bool DpiInfo(out DPIGET g, out string why)
        {
            g = default; why = null;
            int r = GetDisplayConfigBufferSizes(2, out uint np, out uint nm);
            if (r != 0 || np == 0) { why = "no display paths (" + r + ")"; return false; }
            var paths = new byte[np * 72]; var modes = new byte[nm * 64];               // sizes of the two Windows structures
            r = QueryDisplayConfig(2, ref np, paths, ref nm, modes, IntPtr.Zero);
            if (r != 0) { why = "QueryDisplayConfig " + r; return false; }
            g.h = new HEADER { type = -3, size = Marshal.SizeOf(typeof(DPIGET)), adapter = new LUID { low = BitConverter.ToUInt32(paths, 0), high = BitConverter.ToInt32(paths, 4) }, id = BitConverter.ToUInt32(paths, 8) };
            r = DisplayConfigGetDeviceInfo(ref g);
            if (r != 0) { why = "DisplayConfigGetDeviceInfo " + r; return false; }
            return true;
        }
        /// <summary>The scalings this display allows now; empty with a reason when Windows does not say.</summary>
        public static List<int> AllowedScales(out string why)
        {
            if (!DpiInfo(out var g, out why)) return new List<int>();
            int rec = -g.min;
            return Enumerable.Range(0, Scales.Length).Where(i => i <= rec + g.max).Select(i => Scales[i]).ToList();
        }
        public static string SetScale(int percent)
        {
            if (!DpiInfo(out var g, out var why)) return why;
            int rec = -g.min, want = Array.IndexOf(Scales, percent);
            if (want < 0 || want > rec + g.max) return percent + "% not offered (largest " + Scales[Math.Min(Scales.Length - 1, Math.Max(0, rec + g.max))] + "%)";
            var s = new DPISET { h = g.h, rel = want - rec };
            s.h.type = -4; s.h.size = Marshal.SizeOf(typeof(DPISET));
            int r = DisplayConfigSetDeviceInfo(ref s);
            Thread.Sleep(2000);
            return r == 0 ? null : "DisplayConfigSetDeviceInfo " + r;
        }
        [DllImport("user32.dll")] static extern IntPtr MonitorFromPoint(Point p, uint f);
        [DllImport("shcore.dll")] static extern int GetDpiForMonitor(IntPtr m, int type, out uint x, out uint y);
        public static int ScreenScale() { GetDpiForMonitor(MonitorFromPoint(new Point(10, 10), 1), 0, out uint x, out _); return (int)Math.Round(x * 100 / 96.0); }
    }
}
