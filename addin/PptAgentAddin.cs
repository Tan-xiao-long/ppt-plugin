using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Net;
using System.Net.Sockets;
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

    /// <summary>本地服务的生命周期：点开面板才启动，面板关掉就退出。</summary>
    public static class ServiceHost
    {
        public const int Port = 8765;
        private static int _pid;

        public static bool PortOpen(int timeoutMs = 300)
        {
            try
            {
                using (var c = new TcpClient())
                {
                    var ar = c.BeginConnect("127.0.0.1", Port, null, null);
                    if (!ar.AsyncWaitHandle.WaitOne(timeoutMs)) return false;
                    c.EndConnect(ar);
                    return true;
                }
            }
            catch { return false; }
        }

        public static bool Ensure(out string error)
        {
            error = null;
            Log("Ensure: enter");
            if (PortOpen()) { Log("Ensure: already running"); return true; }

            string exe = ResolvePython();
            string root = ProjectRoot();
            string log = Path.Combine(root, "server.log");
            string starter = Path.Combine(root, "start_server.cmd");
            Log("Ensure: root=" + root + " starter=" + File.Exists(starter) + " python=" + exe);
            ProcessStartInfo psi;
            if (File.Exists(starter))
                psi = new ProcessStartInfo("cmd.exe", "/c \"" + starter + "\"");
            else
                psi = new ProcessStartInfo(exe, "-m ppt_agent.server --idle 1800");
            psi.WorkingDirectory = root;
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            try { _pid = Process.Start(psi).Id; Log("Ensure: spawned pid=" + _pid + " exe=" + psi.FileName + " args=" + psi.Arguments); }
            catch (Exception ex) { Log("Ensure: spawn failed " + ex.Message); error = "启动服务失败（" + exe + "）：" + ex.Message; return false; }

            for (int i = 0; i < 80; i++)          // 最多等 20 秒
            {
                if (PortOpen()) { Log("Ensure: port open after " + (i * 250) + "ms"); return true; }
                System.Threading.Thread.Sleep(250);
            }
            string tail = "";
            try
            {
                if (File.Exists(log))
                {
                    string[] lines = File.ReadAllLines(log);
                    int start = Math.Max(0, lines.Length - 4);
                    for (int k = start; k < lines.Length; k++)
                        tail += lines[k] + " | ";
                }
            }
            catch { }
            error = "本地服务启动超时（20 秒）。python=" + exe + "\n" + tail;
            return false;
        }

        /// <summary>优先用注册表里记录的解释器，其次项目根目录的 python_path.txt，最后 PATH。</summary>
        public static string ResolvePython()
        {
            string fromReg = Reg("Python");
            if (fromReg.Length > 0 && File.Exists(fromReg)) return fromReg;
            try
            {
                string hint = Path.Combine(ProjectRoot(), "python_path.txt");
                if (File.Exists(hint))
                {
                    string p = File.ReadAllText(hint).Trim();
                    if (p.Length > 0 && File.Exists(p)) return p;
                }
            }
            catch { }
            return "python";
        }

        public static void StopIfSpawned()
        {
            if (_pid == 0) return;
            try
            {
                using (var wc = new WebClient())
                    wc.UploadString($"http://127.0.0.1:{Port}/api/shutdown", "POST", "{}");
            }
            catch { }
            Thread.Sleep(400);
            try { Process.GetProcessById(_pid).Kill(); } catch { }
            _pid = 0;
        }

        public static string ProjectRoot()
        {
            string fromReg = Reg("Root");
            if (fromReg.Length > 0) return fromReg;
            // ...\addin\bin\PptAgentAddin.dll -> 项目根
            string bin = Path.GetDirectoryName(typeof(ServiceHost).Assembly.Location);
            return Path.GetDirectoryName(Path.GetDirectoryName(bin));
        }

        public static string Reg(string name)
        {
            try
            {
                using (var k = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\PPTAgent"))
                {
                    if (k == null) return "";
                    object v = k.GetValue(name);
                    return v == null ? "" : v.ToString();
                }
            }
            catch { return ""; }
        }

        public static void Log(string message)
        {
            try
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "PptAgent");
                Directory.CreateDirectory(dir);
                File.AppendAllText(Path.Combine(dir, "addin.log"),
                    DateTime.Now.ToString("HH:mm:ss.fff") + " " + message + "\r\n");
            }
            catch { }
        }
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
                ServiceHost.StopIfSpawned();
                string err;
                if (!ServiceHost.Ensure(out err))
                    MessageBox.Show(err, "PPT Agent");
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "PPT Agent"); }
        }

        // ---- automation hooks ----
        public string Ping() { return "pong"; }

        public void ClosePane()
        {
            try
            {
                if (_pane != null && !_pane.IsDisposed)
                    _pane.BeginInvoke(new Action(() => _pane.Close()));
            }
            catch { }
        }

        public bool ServiceRunning() { return ServiceHost.PortOpen(); }

        public string PaneStatus()
        {
            try { return _pane == null ? "no pane" : _pane.SplashText(); }
            catch { return "?"; }
        }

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
                    _pane.FormClosed += (s, e) =>
                    {
                        _pane = null;
                        ServiceHost.StopIfSpawned();   // 面板关了就把服务收掉
                    };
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
            return ServiceHost.ProjectRoot();
        }
    }

    public class AgentPane : Form
    {
        private const int GWL_HWNDPARENT = -8;
        private const uint SWP_NOZORDER = 0x0004;
        private const uint SWP_NOACTIVATE = 0x0010;
        [DllImport("user32.dll")] private static extern int SetWindowLong(IntPtr hWnd, int nIndex, int dwNewLong);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
        [DllImport("user32.dll")]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        private WebView2 _web;
        private Label _splash;
        private System.Windows.Forms.Timer _follow;
        private readonly IntPtr _host;

        public AgentPane()
        {
            Text = "PPT Agent";
            AutoScaleMode = AutoScaleMode.None;
            Width = 430;
            Height = 820;
            StartPosition = FormStartPosition.Manual;
            MinimumSize = new Size(320, 400);
            _host = Process.GetCurrentProcess().MainWindowHandle;

            _splash = new Label
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleCenter,
                Text = "正在启动本地服务…",
                ForeColor = Color.FromArgb(230, 237, 243),
                BackColor = Color.FromArgb(13, 17, 23),
                Font = new Font("Microsoft YaHei", 11F)
            };
            Controls.Add(_splash);
            Load += async (s, e) => await InitAsync();

            _follow = new System.Windows.Forms.Timer { Interval = 800 };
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
                if (_host == IntPtr.Zero || !IsHandleCreated) return;
                RECT r;
                if (!GetWindowRect(_host, out r)) return;
                int hostW = r.Right - r.Left;
                int hostH = r.Bottom - r.Top;
                if (hostW < 200 || hostH < 200) return;
                // 用宿主窗口比例算宽度，避免高 DPI 下被缩放成细条
                int w = Math.Min(900, Math.Max(480, hostW * 3 / 10));
                int h = Math.Max(320, hostH - 8);
                int x = Math.Max(0, r.Right - w - 6);
                int y = r.Top + 4;
                SetWindowPos(Handle, IntPtr.Zero, x, y, w, h, SWP_NOZORDER | SWP_NOACTIVATE);
            }
            catch { }
        }

        public string SplashText() { return _splash == null ? "" : _splash.Text; }

        private async System.Threading.Tasks.Task InitAsync()
        {            // 1. 先按需拉起本地服务（不常驻）
            string err = null;
            await System.Threading.Tasks.Task.Run(() =>
            {
                if (!ServiceHost.Ensure(out err)) { }
            });
            if (!string.IsNullOrEmpty(err))
            {
                _splash.Text = err;
                return;
            }

            // 2. 服务就绪再创建 WebView2，避免 HWND 遮住提示
            _splash.Text = "正在打开界面…";
            try
            {
                _web = new WebView2 { Dock = DockStyle.Fill };
                Controls.Add(_web);
                _web.BringToFront();

                string dataDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "PptAgent", "WebView2");
                Directory.CreateDirectory(dataDir);
                var env = await CoreWebView2Environment.CreateAsync(null, dataDir);
                await _web.EnsureCoreWebView2Async(env);
                _web.CoreWebView2.Settings.AreDevToolsEnabled = true;
                _web.CoreWebView2.Settings.IsStatusBarEnabled = false;
                _web.Source = new Uri("http://127.0.0.1:" + ServiceHost.Port);
                _splash.Visible = false;
            }
            catch (Exception ex)
            {
                _splash.Text = "侧边栏初始化失败：\n" + ex.Message;
            }
        }
    }
}
