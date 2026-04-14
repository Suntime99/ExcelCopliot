using System;
using System.IO;
using System.Reflection;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelCopilotAI.AI;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace ExcelCopilotAI.WebView
{
    /// <summary>
    /// WebView2 初始化公共逻辑（消除 AiChatPane 和 AiChatWindow 的重复代码）
    /// </summary>
    internal static class WebView2Helper
    {
        /// <summary>
        /// 创建并初始化 WebView2 环境
        /// </summary>
        /// <param name="webView">WebView2 控件</param>
        /// <param name="userDataFolderName">UserDataFolder 子目录名（必须唯一，避免锁竞争）</param>
        /// <param name="errorTitle">错误提示标题</param>
        /// <param name="logTag">日志标签</param>
        /// <returns>初始化成功返回 true</returns>
        public static async Task<bool> InitializeWebView2Async(
            WebView2 webView,
            string userDataFolderName,
            string errorTitle,
            string logTag)
        {
            if (webView == null) throw new ArgumentNullException(nameof(webView));

            string userDataFolder = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "ExcelCopilotAI",
                userDataFolderName);
            Directory.CreateDirectory(userDataFolder);

            CoreWebView2Environment env;
            try
            {
                env = await CoreWebView2Environment.CreateAsync(
                    browserExecutableFolder: null,
                    userDataFolder: userDataFolder,
                    options: new CoreWebView2EnvironmentOptions());
            }
            catch (UnauthorizedAccessException ex)
            {
                MessageBox.Show(
                    "WebView2 初始化失败：拒绝访问（E_ACCESSDENIED）。\n\n" +
                    "可能原因：\n" +
                    "1) 当前用户对 WebView2 缓存目录无写权限\n" +
                    "2) 机器禁用了 WebView2 Runtime 或相关组件权限受限\n\n" +
                    "建议：\n" +
                    "A) 确认已安装 Microsoft Edge WebView2 Runtime\n" +
                    "B) 检查目录是否可写：%LocalAppData%\\ExcelCopilotAI\\" + userDataFolderName + "\n" +
                    "C) 若处于企业环境，请检查组策略/安全软件对 WebView2 的限制\n\n" +
                    $"错误详情：{ex.Message}",
                    errorTitle,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "WebView2 初始化失败。\n\n" +
                    "建议：确认 WebView2 Runtime 已安装，并查看是否有安全策略限制。\n\n" +
                    $"错误详情：{ex.Message}",
                    errorTitle,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return false;
            }

            try
            {
                await webView.EnsureCoreWebView2Async(env);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "WebView2 核心初始化失败：" + ex.Message,
                    errorTitle,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return false;
            }

            AiHostLog.Info($"WebView2 core ready ({logTag})");
            return true;
        }

        /// <summary>
        /// 配置 WebView2 虚拟主机、安全策略和消息监听
        /// </summary>
        /// <param name="webView">已初始化的 WebView2 控件</param>
        /// <param name="onMessageReceived">消息接收回调</param>
        /// <returns>配置成功返回 true</returns>
        public static bool ConfigureWebView2(
            WebView2 webView,
            Action<string> onMessageReceived)
        {
            if (webView?.CoreWebView2 == null) return false;

            var core = webView.CoreWebView2;
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string webUiDir = Path.Combine(baseDir, "WebUi");

            if (!Directory.Exists(webUiDir))
            {
                MessageBox.Show(
                    $"未找到 WebUi 前端资源目录：{webUiDir}\n\n" +
                    "请先执行前端构建（pnpm build），或确保 WebUi 文件夹随插件一同发布。",
                    "Excel Copilot 初始化失败",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return false;
            }

            core.SetVirtualHostNameToFolderMapping(
                hostName: "appassets.local",
                folderPath: webUiDir,
                accessKind: CoreWebView2HostResourceAccessKind.DenyCors);

            WebViewSecurity.Apply(core);

            // 【关键修复】启用 WebMessage，否则 JS 端 window.chrome.webview.postMessage 无法送达 C#
            core.Settings.IsWebMessageEnabled = true;

            core.WebMessageReceived += (_, e) =>
            {
                AiHostLog.Info("<=JS " + (e.WebMessageAsJson?.Length ?? 0));
                try { WebMessagePeek.TryLogInbound(e.WebMessageAsJson); } catch (Exception) { }
                onMessageReceived?.Invoke(e.WebMessageAsJson);
            };

            // 加版本参数，避免 WebView2 缓存旧页面
            string ver = "0";
            try
            {
                var asm = Assembly.GetExecutingAssembly();
                ver = File.GetLastWriteTimeUtc(asm.Location).Ticks.ToString();
            }
            catch { /* 版本号获取失败不影响功能 */ }

            // 使用 copilot.html（完整 UI：对话+配置+工具+会话管理）
            core.Navigate($"https://appassets.local/copilot.html?v={ver}");
            return true;
        }

        /// <summary>
        /// 向 WebView2 发送 JSON 消息（线程安全）
        /// </summary>
        public static void SendToJs(
            WebView2 webView,
            object msgObj,
            System.Threading.SynchronizationContext uiCtx,
            Func<bool> isDisposed,
            Action<Action> beginInvoke)
        {
            if (isDisposed()) return;

            void doSend()
            {
                try
                {
                    var core = webView.CoreWebView2;
                    if (core == null)
                    {
                        AiHostLog.Info("SendToJs skipped: CoreWebView2 is null");
                        return;
                    }
                    string json = JsonCompat.Serialize(msgObj);
                    core.PostWebMessageAsJson(json);
                    AiHostLog.Info("=>JS " + json.Length);
                }
                catch (Exception ex)
                {
                    AiHostLog.Info("SendToJs error: " + ex.Message);
                }
            }

            try
            {
                if (uiCtx != null && System.Threading.SynchronizationContext.Current != uiCtx)
                {
                    uiCtx.Post(_ => doSend(), null);
                    return;
                }
                if (webView.InvokeRequired)
                {
                    beginInvoke(doSend);
                    return;
                }
            }
            catch (Exception ex) { AiHostLog.Warn("SendToJs dispatch error: " + ex.Message); }

            doSend();
        }
    }
}
