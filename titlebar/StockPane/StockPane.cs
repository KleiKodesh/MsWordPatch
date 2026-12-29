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
        public object Names(bool hebrew) => hebrew ? (object)new HebrewNames() : new EnglishNames();
        public long Content() => Ui(() => _content != null && !_content.IsDisposed ? _content.Handle.ToInt64() : 0L);
        public void SetVisible(bool on) => Ui(() => { _pane.Visible = on; return 0; });
        public bool IsVisible() => Ui(() => _pane != null && (bool)_pane.Visible);
        public int Dock() => Ui(() => (int)_pane.DockPosition);
        public void SetDock(int dock) => Ui(() => { _pane.DockPosition = dock; return 0; });
        public void Close() => Ui(() => { Remove(); return 0; });
        void Remove() { if (_pane == null) return; try { _pane.Delete(); } catch { } _pane = null; _content = null; }
    }
}
