using Microsoft.Web.WebView2.Core;

namespace ExcelCopilotAI.WebView
{
    /// <summary>
    /// WebView2 安全策略配置
    /// </summary>
    public static class WebViewSecurity
    {
        public static void Apply(CoreWebView2 core)
        {
            core.NavigationStarting += (_, e) =>
            {
                if (!e.Uri.StartsWith("https://appassets.local/", System.StringComparison.OrdinalIgnoreCase))
                {
                    e.Cancel = true;
                }
            };

            core.NewWindowRequested += (_, e) => { e.Handled = true; };

            core.DownloadStarting += (_, e) => { e.Cancel = true; };

            core.PermissionRequested += (_, e) => { e.State = CoreWebView2PermissionState.Deny; };

            core.Settings.AreDefaultContextMenusEnabled = false;
            core.Settings.AreDevToolsEnabled = false;
            core.Settings.IsStatusBarEnabled = false;
        }
    }
}

