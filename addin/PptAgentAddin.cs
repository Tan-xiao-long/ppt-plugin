using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace PptAgent
{
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),
     InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object Application,
                          [In, MarshalAs(UnmanagedType.I4)] ext_ConnectMode ConnectMode,
                          [In, MarshalAs(UnmanagedType.IDispatch)] object AddInInst,
                          [In, Out, MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
        void OnDisconnection([In, MarshalAs(UnmanagedType.I4)] ext_DisconnectMode RemoveMode,
                             [In, Out, MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
        void OnAddInsUpdate([In, Out, MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
        void OnStartupComplete([In, Out, MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
        void OnBeginShutdown([In, Out, MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
    }

    [ComImport, Guid("000C0396-0000-0000-C000-000000000046"),
     InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string RibbonID);
    }

    [ComImport, Guid("000C0395-0000-0000-C000-000000000046"),
     InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonControl
    {
        string Id { get; }
        object Context { get; }
        string Tag { get; }
    }

    public enum ext_ConnectMode
    {
        ext_cm_AfterStartup = 0, ext_cm_Startup = 1, ext_cm_External = 2, ext_cm_CommandLine = 3
    }

    public enum ext_DisconnectMode
    {
        ext_dm_HostShutdown = 0, ext_dm_UserClosed = 1
    }

    [ComVisible(true)]
    [Guid("7C3E9A21-5B4D-4E8A-9F61-2D7B8C0A4E13")]
    [ProgId("PptAgent.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private object _app;
        private AgentPane _pane;
        private Thread _ui;

        public void OnConnection(object Application, ext_ConnectMode ConnectMode,
                                object AddInInst, ref Array custom)
        {
            try
            {
                _app = Application;
                // expose ourselves as COMAddIn.Object for automation / testing
                AddInInst.GetType().InvokeMember("Object", BindingFlags.SetProperty,
                    null, AddInInst, new object[] { this });
            }
            catch { }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            try
            {
                if (_pane != null && !_pane.IsDisposed)
                    _pane.BeginInvoke(new Action(() => _pane.Close()));
            }
            catch { }
            _pane = null;
            _ui = null;
            _app = null;
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        public string GetCustomUI(string RibbonID)
        {
            return @"
<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">
  <ribbon>
    <tabs>
      <tab id=""PptAgentTab"" label=""PPT Agent"">
        <group id=""PptAgentGroup"" label=""AI 侧边栏"">
          <button id=""btnPane"" label=""打开侧边栏"" size=""large"" onAction=""OnOpenPane""
                  screentip=""用自然语言修改当前演示文稿"" />
          <button id=""btnRestart"" label=""重启服务"" size=""large"" onAction=""OnRestartService""
                  screentip=""后端无响应时点这里"" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        public void OnOpenPane(IRibbonControl control) { ShowPane(); }

        public void OnRestartService(IRibbonControl control)
        {
            try
            {
                string root = ProjectRoot();
                var psi = new ProcessStartInfo
                {
                    FileName = "python",
                    Arguments = "-m ppt_agent.server",
                    WorkingDirectory = root,
                    UseShellExecute = true,
                    WindowStyle = ProcessWindowStyle.Hidden
                };
                Process.Start(psi);
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "PPT Agent"); }
        }

        // ---- automation hooks ----
        public string Ping() { return "pong"; }

        public void ShowPane()
        {
            if (_ui != null && _ui.IsAlive && _pane != null && !_pane.IsDisposed)
            {
                try
                {
                    _pane.BeginInvoke(new Action(() =>
                    {
                        _pane.Show();
                        _pane.WindowState = FormWindowState.Normal;
                        _pane.Activate();
                        _pane.BringToFront();
                    }));
                    return;
                }
                catch { }
            }
            // 在专用 STA 线程里建窗体和消息循环：WebView2 需要 COM 已初始化
            _ui = new Thread(() =>
            {
                try
                {
                    Application.EnableVisualStyles();
                    _pane = new AgentPane();
                    _pane.FormClosed += (s, e) => { _pane = null; };
                    Application.Run(_pane);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("侧边栏启动失败：\n" + ex, "PPT Agent");
                }
            });
            _ui.SetApartmentState(ApartmentState.STA);
            _ui.IsBackground = true;
            _ui.Start();
        }

        private static string ProjectRoot()
        {
            string dir = Path.GetDirectoryName(typeof(Connect).Assembly.Location);
            return Path.GetDirectoryName(dir);
        }
    }

    public class AgentPane : Form
    {
        private const int GWL_HWNDPARENT = -8;
        [DllImport("user32.dll")] private static extern int SetWindowLong(IntPtr hWnd, int nIndex, int dwNewLong);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        private WebView2 _web;
        private Timer _follow;
        private readonly IntPtr _host;

        public AgentPane()
        {
            Text = "PPT Agent";
            Width = 430;
            Height = 820;
            StartPosition = FormStartPosition.Manual;
            MinimumSize = new Size(320, 400);
            _host = Process.GetCurrentProcess().MainWindowHandle;

            _web = new WebView2 { Dock = DockStyle.Fill };
            Controls.Add(_web);
            Load += async (s, e) => await InitAsync();

            _follow = new Timer { Interval = 800 };
            _follow.Tick += (s, e) => AlignToHost();
            _follow.Start();
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            if (_host != IntPtr.Zero)
            {
                try { SetWindowLong(Handle, GWL_HWNDPARENT, _host.ToInt32()); } catch { }
            }
            AlignToHost();
        }

        private void AlignToHost()
        {
            try
            {
                if (_host == IntPtr.Zero) return;
                RECT r;
                if (!GetWindowRect(_host, out r)) return;
                int h = Math.Max(300, r.Bottom - r.Top - 8);
                int x = Math.Max(0, r.Right - Width - 6);
                int y = r.Top + 4;
                if (Location.X != x || Location.Y != y || Height != h)
                {
                    Height = h;
                    Location = new Point(x, y);
                }
            }
            catch { }
        }

        private async System.Threading.Tasks.Task InitAsync()
        {
            try
            {
                string dataDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "PptAgent", "WebView2");
                Directory.CreateDirectory(dataDir);
                var env = await CoreWebView2Environment.CreateAsync(null, dataDir);
                await _web.EnsureCoreWebView2Async(env);
                _web.CoreWebView2.Settings.AreDevToolsEnabled = true;
                _web.CoreWebView2.Settings.IsStatusBarEnabled = false;
                _web.Source = new Uri("http://127.0.0.1:8765");
            }
            catch (Exception ex)
            {
                MessageBox.Show("侧边栏初始化失败：\n" + ex.Message +
                                "\n\n请确认后端已启动（run.bat）。", "PPT Agent");
            }
        }
    }
}
