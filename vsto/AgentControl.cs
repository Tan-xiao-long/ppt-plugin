using System;
using System.Drawing;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace PptAgentVsto
{
    /// <summary>停靠面板里的内容：启动服务 + 承载 WebView2。</summary>
    public class AgentControl : UserControl
    {
        private WebView2 _web;
        private Label _splash;

        public AgentControl()
        {
            BackColor = Color.FromArgb(13, 17, 23);
            _splash = new Label
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleCenter,
                Text = "正在启动本地服务…",
                ForeColor = Color.FromArgb(230, 237, 243),
                BackColor = Color.FromArgb(13, 17, 23),
                Font = new Font("Microsoft YaHei", 10F)
            };
            Controls.Add(_splash);
            Load += async (s, e) => await InitAsync();
        }

        private async Task InitAsync()
        {
            string err = null;
            await Task.Run(() => { ServiceHost.Ensure(out err); });
            if (!string.IsNullOrEmpty(err))
            {
                _splash.Text = err;
                return;
            }

            _splash.Text = "正在打开界面…";
            try
            {
                _web = new WebView2 { Dock = DockStyle.Fill };
                Controls.Add(_web);
                _web.BringToFront();

                var env = await CoreWebView2Environment.CreateAsync(null, ServiceHost.DataDir());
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

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { ServiceHost.StopIfSpawned(); } catch { }
            }
            base.Dispose(disposing);
        }
    }
}
