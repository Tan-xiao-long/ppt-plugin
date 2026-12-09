using System;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Threading;
using Microsoft.Win32;

namespace PptAgentVsto
{
    /// <summary>本地服务生命周期：面板打开时启动，关闭时退出。</summary>
    internal static class ServiceHost
    {
        public const int Port = 8765;
        private static int _pid;

        public static string ProjectRoot()
        {
            string fromReg = Reg("Root");
            if (fromReg.Length > 0) return fromReg;
            return Path.GetDirectoryName(typeof(ServiceHost).Assembly.Location);
        }

        public static string PythonExe()
        {
            string p = Reg("Python");
            return p.Length > 0 && File.Exists(p) ? p : "python";
        }

        public static string DataDir()
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "PptAgent", "WebView2");
            Directory.CreateDirectory(dir);
            return dir;
        }

        public static string Reg(string name)
        {
            try
            {
                using (var k = Registry.CurrentUser.OpenSubKey(@"Software\PPTAgent"))
                {
                    if (k == null) return "";
                    object v = k.GetValue(name);
                    return v == null ? "" : v.ToString();
                }
            }
            catch { return ""; }
        }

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
            if (PortOpen()) return true;

            string root = ProjectRoot();
            string starter = Path.Combine(root, "start_server.cmd");
            System.Diagnostics.ProcessStartInfo psi;
            if (File.Exists(starter))
                psi = new System.Diagnostics.ProcessStartInfo("cmd.exe", "/c \"" + starter + "\"");
            else
                psi = new System.Diagnostics.ProcessStartInfo(PythonExe(),
                    "-m ppt_agent.server --idle 1800");
            psi.WorkingDirectory = root;
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;

            try { _pid = System.Diagnostics.Process.Start(psi).Id; }
            catch (Exception ex) { error = "启动服务失败：" + ex.Message; return false; }

            for (int i = 0; i < 80; i++)
            {
                if (PortOpen()) return true;
                Thread.Sleep(250);
            }
            error = "本地服务启动超时（20 秒）。";
            return false;
        }

        public static void StopIfSpawned()
        {
            if (_pid == 0) return;
            try
            {
                using (var wc = new WebClient())
                    wc.UploadString("http://127.0.0.1:" + Port + "/api/shutdown", "POST", "{}");
            }
            catch { }
            Thread.Sleep(300);
            try { System.Diagnostics.Process.GetProcessById(_pid).Kill(); } catch { }
            _pid = 0;
        }
    }
}
