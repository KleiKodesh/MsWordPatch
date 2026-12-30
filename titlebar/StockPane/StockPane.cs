using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace TitleBarTest
{
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object application, [In] int connectMode, [In, MarshalAs(UnmanagedType.IDispatch)] object addIn, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection([In] int removeMode, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComImport, Guid("000C033E-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICustomTaskPaneConsumer
    {
        [DispId(1)] void CTPFactoryAvailable([In, MarshalAs(UnmanagedType.IDispatch)] object factory);
    }

    [ComVisible(true), Guid("6C0E2B6B-6F0E-4C0B-9C39-2C9A54F3A101"), ProgId("TitleBarTest.StockContent"), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class StockContent : UserControl
    {
        internal static StockContent Last;
        public StockContent() { Last = this; BackColor = Color.White; }
    }

    // Two objects made like the add-in's VbaCommands (a dual interface, no type library), alike but for a Hebrew method name:
    // does calling by name depend on it?
    [ComVisible(true), InterfaceType(ComInterfaceType.InterfaceIsDual)] public interface IEnglishNames { void Hello(); void Other(); }
    [ComVisible(true), InterfaceType(ComInterfaceType.InterfaceIsDual)] public interface IHebrewNames { void Hello(); void שלום(); }
    [ComVisible(true), ClassInterface(ClassInterfaceType.None)] public class EnglishNames : IEnglishNames { public void Hello() { } public void Other() { } }
    [ComVisible(true), ClassInterface(ClassInterfaceType.None)] public class HebrewNames : IHebrewNames { public void Hello() { } public void שלום() { } }

    /// <summary>COMAddIns("TitleBarTest.StockPane").Object: calls come from the test program and run on Word's own thread.</summary>
    [ComVisible(true), Guid("6C0E2B6B-6F0E-4C0B-9C39-2C9A54F3A102"), ProgId("TitleBarTest.StockPane"), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class StockAddIn : IDTExtensibility2, ICustomTaskPaneConsumer
    {
        Control _ui;
        dynamic _factory, _pane;
        StockContent _content;
        object _app;

        public void OnConnection(object application, int connectMode, object addIn, ref Array custom)
        {
            _app = application;
            _ui = new Control();
            _ = _ui.Handle;                                       // a window on Word's own thread
            ((dynamic)addIn).Object = this;
        }
        public void OnDisconnection(int removeMode, ref Array custom) { _pane = null; _factory = null; }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }
        public void CTPFactoryAvailable(object factory) { _factory = factory; }

        T Ui<T>(Func<T> f) => (T)_ui.Invoke(f);

        /// <summary>Opens the pane in the active window (dock: 0 left, 2 right) and returns its content's window handle.</summary>
        public long Show(int dock, int width) => Ui(() =>
        {
            Remove();
            _pane = _factory.CreateCTP("TitleBarTest.StockContent", "Stock pane", Type.Missing);
            _content = StockContent.Last;
            _pane.DockPosition = dock;
            _pane.Width = width;
            _pane.Visible = true;
            return _content.Handle.ToInt64();
        });
        /// <summary>Runs a command of another add-in's object from inside Word: by name, as a VBA macro does, or (interfaceDll given) through its .NET interface, which needs no lookup of names.</summary>
        public string RunOther(string progId, string command, string interfaceDll, string interfaceName) => Ui(() =>
        {
            try
            {
                object target = ((dynamic)_app).COMAddIns.Item(progId).Object;
                if (interfaceDll == "") target.GetType().InvokeMember(command, System.Reflection.BindingFlags.InvokeMethod, null, target, null);
                else System.Reflection.Assembly.LoadFrom(interfaceDll).GetType(interfaceName, true).GetMethod(command).Invoke(target, null);
                return "";
            }
            catch (Exception ex) { ex = ex.InnerException ?? ex; return ex.GetType().Name + " 0x" + ex.HResult.ToString("X8") + " " + ex.Message; }
        });
        // ── for the proof: why a piece of ours is not seen on Office's title ──

        /// <summary>
        /// Asks Windows whether a window already has a DirectComposition layer: only one may exist for each of "over its children" and
        /// "under its children", and only the window's own process may ask. "ok" = none there (the one just made is let go at once).
        /// </summary>
        public string Layer(long hwnd) => Ui(() => Dcomp.Ask((IntPtr)hwnd));
        /// <summary>The same question about a window of ours: before, while we hold a layer on it, and after. Shows that the question works.</summary>
        public string LayerControl() => Ui(() => { using (var c = new Control()) return Dcomp.Control(c.Handle); });

        sealed class Piece : Control
        {
            readonly IntPtr _in; readonly Rectangle _at;
            public Piece(IntPtr parent, Rectangle at) { _in = parent; _at = at; BackColor = Color.Magenta; CreateControl(); }
            public bool LetsThrough;                               // its mouse goes to the window under it, as our bar's empty part does
            protected override void WndProc(ref Message m) { if (LetsThrough && m.Msg == 0x84) { m.Result = (IntPtr)(-1); return; } base.WndProc(ref m); }
            protected override CreateParams CreateParams
            {
                get { var p = base.CreateParams; p.Parent = _in; p.X = _at.X; p.Y = _at.Y; p.Width = _at.Width; p.Height = _at.Height; p.Style |= 0x40000000 | 0x10000000 | 0x04000000 /*CHILD|VISIBLE|CLIPSIBLINGS: as our bar*/; return p; }
            }
        }
        Piece _piece;
        [DllImport("user32.dll")] static extern bool ScreenToClient(IntPtr h, ref Point p);
        /// <summary>A plain magenta window made as our bar is made: a child of the strip, at a place of the screen.</summary>
        public long PutPiece(long strip, int x, int y, int width, int height) => Ui(() =>
        {
            _piece?.Dispose();
            var at = new Point(x, y); ScreenToClient((IntPtr)strip, ref at);
            _piece = new Piece((IntPtr)strip, new Rectangle(at, new Size(width, height)));
            return _piece.Handle.ToInt64();
        });
        public void PieceLetsThrough(bool on) => Ui(() => { if (_piece != null) _piece.LetsThrough = on; return 0; });

        // ── what Word's windows are told by a double click ──
        delegate IntPtr HookProc(int code, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] static extern IntPtr SetWindowsHookEx(int id, HookProc p, IntPtr module, uint thread);
        [DllImport("user32.dll")] static extern bool UnhookWindowsHookEx(IntPtr h);
        [DllImport("user32.dll")] static extern IntPtr CallNextHookEx(IntPtr h, int code, IntPtr w, IntPtr l);
        [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, System.Text.StringBuilder s, int n);
        [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int m, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, int m, IntPtr w, IntPtr l);
        HookProc _got, _sent; IntPtr _gotHook, _sentHook; readonly System.Collections.Generic.List<string> _heard = new System.Collections.Generic.List<string>();
        static string Told(int m) => m == 0x201 ? "DOWN" : m == 0x202 ? "UP" : m == 0x203 ? "DOUBLE" : m == 0xA1 ? "NC DOWN" : m == 0xA2 ? "NC UP" : m == 0xA3 ? "NC DOUBLE" : m == 0x215 ? "capture lost" : m == 0x112 ? "SYSCOMMAND" : m == 0x210 ? "child clicked" : null;
        void Hear(string how, IntPtr h, int m, IntPtr w)
        {
            string t = Told(m); if (t == null || _heard.Count > 60) return;
            var c = new System.Text.StringBuilder(100); GetClassName(h, c, 100);
            _heard.Add(how + " " + t + " " + c + (m == 0x112 || m == 0xA1 || m == 0xA3 ? " " + w.ToInt64().ToString("X") : ""));
        }
        /// <summary>Starts to note the clicks Word's windows are told of ("got": from the mouse; "sent": by another window).</summary>
        public void Listen() => Ui(() =>
        {
            _heard.Clear();
            _got = (c, w, l) => { if (c >= 0 && w.ToInt64() == 1) Hear("got", Marshal.ReadIntPtr(l), Marshal.ReadInt32(l, IntPtr.Size), Marshal.ReadIntPtr(l, IntPtr.Size * 2)); return CallNextHookEx(IntPtr.Zero, c, w, l); };
            _sent = (c, w, l) => { if (c >= 0) Hear("sent", Marshal.ReadIntPtr(l, IntPtr.Size * 3), Marshal.ReadInt32(l, IntPtr.Size * 2), Marshal.ReadIntPtr(l, IntPtr.Size)); return CallNextHookEx(IntPtr.Zero, c, w, l); };
            _gotHook = SetWindowsHookEx(3 /*GETMESSAGE*/, _got, IntPtr.Zero, GetCurrentThreadId());
            _sentHook = SetWindowsHookEx(4 /*CALLWNDPROC*/, _sent, IntPtr.Zero, GetCurrentThreadId());
            return 0;
        });
        public string Heard() => Ui(() => { UnhookWindowsHookEx(_gotHook); UnhookWindowsHookEx(_sentHook); return string.Join(", ", _heard); });
        /// <summary>Tells a window of a double click at a place of the screen, as Windows would; returns what the window says that place is.</summary>
        public long TellDouble(long hwnd, int x, int y) => Ui(() =>
        {
            var h = (IntPtr)hwnd; var at = new Point(x, y); ScreenToClient(h, ref at);
            long place = SendMessage(h, 0x84, IntPtr.Zero, (IntPtr)((y << 16) | (x & 0xFFFF))).ToInt64();
            if (place == 1) PostMessage(h, 0x203, (IntPtr)1, (IntPtr)((at.Y << 16) | (at.X & 0xFFFF))); else PostMessage(h, 0xA3, (IntPtr)place, (IntPtr)((y << 16) | (x & 0xFFFF)));
            return place;
        });
        public void RemovePiece() => Ui(() => { _piece?.Dispose(); _piece = null; return 0; });

        public object Names(bool hebrew) => hebrew ? (object)new HebrewNames() : new EnglishNames();
        public long Content() => Ui(() => _content != null && !_content.IsDisposed ? _content.Handle.ToInt64() : 0L);
        public void SetVisible(bool on) => Ui(() => { _pane.Visible = on; return 0; });
        public bool IsVisible() => Ui(() => _pane != null && (bool)_pane.Visible);
        public int Dock() => Ui(() => (int)_pane.DockPosition);
        public void SetDock(int dock) => Ui(() => { _pane.DockPosition = dock; return 0; });
        public void Close() => Ui(() => { Remove(); return 0; });
        void Remove() { if (_pane == null) return; try { _pane.Delete(); } catch { } _pane = null; _content = null; }
    }

    static class Dcomp
    {
        [ComImport, Guid("C37EA93A-E7AA-450D-B16F-9746CB0407F3"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IDCompositionDevice
        {
            [PreserveSig] int Commit();
            [PreserveSig] int WaitForCommitCompletion();
            [PreserveSig] int GetFrameStatistics(IntPtr statistics);
            [PreserveSig] int CreateTargetForHwnd(IntPtr hwnd, [MarshalAs(UnmanagedType.Bool)] bool topmost, out IntPtr target);
        }
        [DllImport("dcomp.dll")] static extern int DCompositionCreateDevice(IntPtr dxgiDevice, [In] ref Guid iid, [MarshalAs(UnmanagedType.Interface)] out IDCompositionDevice device);

        static IDCompositionDevice Device(out string why)
        {
            var iid = typeof(IDCompositionDevice).GUID;
            int hr = DCompositionCreateDevice(IntPtr.Zero, ref iid, out var d);
            why = hr == 0 ? "" : "no device: " + Name(hr);
            return hr == 0 ? d : null;
        }
        static string Name(int hr) => hr == 0 ? "ok" : hr == unchecked((int)0x88980800) ? "ALREADY COMPOSED" : "0x" + hr.ToString("X8");
        static string One(IDCompositionDevice d, IntPtr h, bool over) { int hr = d.CreateTargetForHwnd(h, over, out var t); if (t != IntPtr.Zero) Marshal.Release(t); return Name(hr); }
        static string Both(IDCompositionDevice d, IntPtr h) => "over children: " + One(d, h, true) + ", under children: " + One(d, h, false);
        public static string Ask(IntPtr h) { try { var d = Device(out var why); if (d == null) return why; try { return Both(d, h); } finally { Marshal.ReleaseComObject(d); } } catch (Exception ex) { return ex.GetType().Name + " " + ex.Message; } }
        public static string Control(IntPtr h)
        {
            try
            {
                var d = Device(out var why); if (d == null) return why;
                try
                {
                    string before = Both(d, h);
                    int hr = d.CreateTargetForHwnd(h, true, out var held);
                    string during = Both(d, h);
                    if (held != IntPtr.Zero) Marshal.Release(held);
                    return "before [" + before + "]; while we hold one over the children (" + Name(hr) + ") [" + during + "]; after [" + Both(d, h) + "]";
                }
                finally { Marshal.ReleaseComObject(d); }
            }
            catch (Exception ex) { return ex.GetType().Name + " " + ex.Message; }
        }
    }
}
