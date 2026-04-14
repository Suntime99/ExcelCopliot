using System;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelCopilotAI.AI;
using Microsoft.Web.WebView2.WinForms;

namespace ExcelCopilotAI.WebView
{
    /// <summary>
    /// AI 独立窗口（WinForms Form + WebView2）
    /// </summary>
    public sealed class AiChatWindow : Form
    {
        private readonly WebView2 _webView;
        private readonly WebMessageRouter _router;
        private volatile bool _initialized;
        private System.Threading.SynchronizationContext _uiCtx;

        public AiChatWindow()
        {
            Text = "Excel Copilot - 财务分析";
            Width = 1280;
            Height = 800;
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.Sizable;
            MinimumSize = new System.Drawing.Size(900, 600);
            ShowInTaskbar = true;

            _webView = new WebView2 { Dock = DockStyle.Fill };
            Controls.Add(_webView);

            _router = new WebMessageRouter(SendToJs);
            Shown += async (_, __) =>
            {
                try { await InitializeAsync(); }
                catch (Exception ex) { AiHostLog.Error("AiChatWindow.InitializeAsync failed: " + ex.ToString()); }
            };
            FormClosed += (_, __) => AiPaneManager.NotifyWindowClosed(this);
        }

        private async Task InitializeAsync()
        {
            if (_initialized) return;
            _initialized = true;
            _uiCtx = System.Threading.SynchronizationContext.Current;

            if (!await WebView2Helper.InitializeWebView2Async(_webView, "WebView2Window", "Excel Copilot 窗口初始化失败", "window"))
            {
                _initialized = false;
                return;
            }

            WebView2Helper.ConfigureWebView2(_webView, json =>
            {
                _router.HandleFromJs(json);
            });
        }

        private void SendToJs(object msgObj)
        {
            WebView2Helper.SendToJs(_webView, msgObj, _uiCtx, () => IsDisposed, action => BeginInvoke((Action)action));
        }
    }
}
