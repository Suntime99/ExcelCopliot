using System;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelCopilotAI.AI;
using Microsoft.Web.WebView2.WinForms;

namespace ExcelCopilotAI.WebView
{
    /// <summary>
    /// AI 对话右侧面板（Excel-DNA CustomTaskPane 承载 WinForms UserControl）
    /// </summary>
    public sealed class AiChatPane : UserControl
    {
        private readonly WebView2 _webView;
        private readonly WebMessageRouter _router;
        private volatile bool _initialized;
        private System.Threading.SynchronizationContext _uiCtx;

        public AiChatPane()
        {
            Dock = DockStyle.Fill;

            _webView = new WebView2
            {
                Dock = DockStyle.Fill
            };
            Controls.Add(_webView);

            _router = new WebMessageRouter(SendToJs);

            HandleCreated += async (_, __) =>
            {
                try { await InitializeAsync(); }
                catch (Exception ex) { AiHostLog.Error("AiChatPane.InitializeAsync failed: " + ex.ToString()); }
            };
        }

        public AiChatPane(string _)
            : this()
        {
            // 兼容外部调用：允许传入字符串参数（例如将来用于指定初始模板/场景）
        }

        private async Task InitializeAsync()
        {
            if (_initialized) return;
            _initialized = true;
            _uiCtx = System.Threading.SynchronizationContext.Current;

            if (!await WebView2Helper.InitializeWebView2Async(_webView, "WebView2Pane", "Excel Copilot 面板初始化失败", "pane"))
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
