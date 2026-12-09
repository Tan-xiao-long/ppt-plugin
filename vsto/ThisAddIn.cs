using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Office.Tools;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptAgentVsto
{
    /// <summary>暴露给外部自动化的入口（也用于验收测试）。</summary>
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class Automation
    {
        public string Ping() { return "pong"; }
        public void TogglePane() { Globals.ThisAddIn.TogglePane(); }
        public bool ServiceRunning() { return ServiceHost.PortOpen(); }
        public int PaneWidth() { return Globals.ThisAddIn.PaneWidth(); }
        public bool PaneVisible() { return Globals.ThisAddIn.PaneVisible(); }
    }

    public partial class ThisAddIn
    {
        private const int WM_APP_TOGGLE = 0x8000 + 1;

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern bool PostMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        private CustomTaskPane _pane;
        private AgentControl _control;
        private Automation _automation;
        private MarshalWindow _marshal;
        private int _mainThread;

        /// <summary>主线程消息泵：任务窗格只能在 Office 主线程创建。</summary>
        private sealed class MarshalWindow : NativeWindow
        {
            private readonly ThisAddIn _owner;
            public MarshalWindow(ThisAddIn owner) { _owner = owner; }

            protected override void WndProc(ref Message m)
            {
                if (m.Msg == WM_APP_TOGGLE)
                {
                    _owner.TogglePaneCore();
                    return;
                }
                base.WndProc(ref m);
            }
        }

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            try
            {
                _mainThread = Thread.CurrentThread.ManagedThreadId;
                _marshal = new MarshalWindow(this);
                _marshal.CreateHandle(new CreateParams { Caption = "PptAgentMarshal" });
                Log("Startup ok, thread=" + _mainThread);
                if (ServiceHost.Reg("AutoOpen") == "1")
                    TogglePaneCore();
            }
            catch (Exception ex)
            {
                Log("Startup failed: " + ex);
            }
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            try
            {
                if (_pane != null) _pane.Visible = false;
                ServiceHost.StopIfSpawned();
            }
            catch { }
        }

        /// <summary>任意线程可调：不是主线程就投递到主线程执行。</summary>
        public void TogglePane()
        {
            if (Thread.CurrentThread.ManagedThreadId == _mainThread)
            {
                TogglePaneCore();
                return;
            }
            if (_marshal != null && _marshal.Handle != IntPtr.Zero)
                PostMessage(_marshal.Handle, WM_APP_TOGGLE, IntPtr.Zero, IntPtr.Zero);
            else
                Log("TogglePane: no marshal window, dropped");
        }

        private void TogglePaneCore()
        {
            if (_pane != null && _pane.Visible)
            {
                try { CustomTaskPanes.Remove(_pane); } catch { }
                _pane = null;
                _control = null;
                ServiceHost.StopIfSpawned();
                Log("TogglePane: closed, service stopped");
                return;
            }
            if (_pane != null)
            {
                _pane.Visible = true;
                return;
            }
            try
            {
                if (Application.Presentations.Count == 0)
                    Application.Presentations.Add();
                var win = Application.ActiveWindow;
                Log("TogglePane: window=" + (win == null ? "null" : "ok"));

                _control = new AgentControl();
                _pane = CustomTaskPanes.Add(_control, "PPT Agent", win);
                _pane.Width = 430;
                _pane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                _pane.Visible = true;
                Log("TogglePane: created, width=" + _pane.Width);
            }
            catch (Exception ex)
            {
                Log("TogglePane failed: " + ex);
            }
        }

        public int PaneWidth() { return _pane == null ? 0 : (int)_pane.Width; }
        public bool PaneVisible() { return _pane != null && _pane.Visible; }

        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            Log("CreateRibbonExtensibilityObject called");
            return new Ribbon();
        }

        protected override object RequestComAddInAutomationService()
        {
            if (_automation == null) _automation = new Automation();
            return _automation;
        }

        internal static void Log(string message)
        {
            try
            {
                string dir = System.IO.Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "PptAgent");
                System.IO.Directory.CreateDirectory(dir);
                System.IO.File.AppendAllText(System.IO.Path.Combine(dir, "vsto.log"),
                    DateTime.Now.ToString("HH:mm:ss.fff") + " " + message + "\r\n");
            }
            catch { }
        }

        #region VSTO 生成的代码

        private void InternalStartup()
        {
            Startup += new EventHandler(ThisAddIn_Startup);
            Shutdown += new EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
    }
}
