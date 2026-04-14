using System;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelCopilotAI;
using Microsoft.Web.WebView2.WinForms;

namespace ExcelCopilotAI.WebView
{
    /// <summary>
    /// PDF 导出服务（使用隐藏 WebView2 实现 HTML→PDF）
    /// </summary>
    public static class PdfExportService
    {
        private const int ExportTimeoutMs = 30000; // 30秒超时
        private const int PdfWindowWidth = 800;
        private const int PdfWindowHeight = 600;

        public static Task<string> ExportHtmlToPdfAsync(string html, string fileName = null)
        {
            var tcs = new TaskCompletionSource<string>();

            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "ExcelCopilotAI",
                "Exports");
            Directory.CreateDirectory(dir);

            string safe = string.IsNullOrWhiteSpace(fileName) ? "Copilot_Reply.pdf" : fileName.Trim();
            if (!safe.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) safe += ".pdf";
            // 安全过滤：移除路径遍历字符
            safe = Path.GetFileName(safe);
            string path = Path.Combine(dir, DateTime.Now.ToString("yyyyMMdd_HHmmss_") + safe);

            // 超时保护
            var cts = new System.Threading.CancellationTokenSource(ExportTimeoutMs);
            cts.Token.Register(() =>
            {
                if (!tcs.Task.IsCompleted)
                    tcs.TrySetException(new TimeoutException("PDF 导出超时"));
            });

            // 必须在 UI 线程创建 WebView2
            ExcelThreadInvoker.Run(() =>
            {
                var form = new Form
                {
                    ShowInTaskbar = false,
                    WindowState = FormWindowState.Minimized,
                    FormBorderStyle = FormBorderStyle.None,
                    Opacity = 0.0,
                    Width = PdfWindowWidth,
                    Height = PdfWindowHeight
                };

                var wv = new WebView2 { Dock = DockStyle.Fill };
                form.Controls.Add(wv);

                async void Cleanup(Exception ex = null)
                {
                    try { if (ex != null && !tcs.Task.IsCompleted) tcs.TrySetException(ex); }
                    catch (Exception e) { AiHostLog.Warn("PdfExport tcs.SetException: " + e.Message); }
                    try { if (ex == null && !tcs.Task.IsCompleted) tcs.TrySetResult(path); }
                    catch (Exception e) { AiHostLog.Warn("PdfExport tcs.SetResult: " + e.Message); }
                    try { wv.Dispose(); } catch (Exception e) { AiHostLog.Warn("PdfExport wv.Dispose error: " + e.Message); }
                    try { form.Close(); form.Dispose(); } catch (Exception e) { AiHostLog.Warn("PdfExport form cleanup error: " + e.Message); }
                    try { cts.Dispose(); } catch (Exception e) { AiHostLog.Warn("PdfExport cts.Dispose error: " + e.Message); }
                }

                form.Shown += async (_, __) =>
                {
                    try
                    {
                        await wv.EnsureCoreWebView2Async();
                        wv.CoreWebView2.NavigationCompleted += async (_, e) =>
                        {
                            try
                            {
                                if (!e.IsSuccess) throw new Exception("页面加载失败，无法导出PDF");
                                bool ok = await wv.CoreWebView2.PrintToPdfAsync(path);
                                if (!ok) throw new Exception("PrintToPdfAsync 返回 false");
                                Cleanup();
                            }
                            catch (Exception ex2)
                            {
                                Cleanup(ex2);
                            }
                        };
                        wv.NavigateToString(html ?? "<html><body></body></html>");
                    }
                    catch (Exception ex1)
                    {
                        Cleanup(ex1);
                    }
                };

                form.Show();
            }, tag: "PdfExportService.ExportHtmlToPdfAsync");

            return tcs.Task;
        }
    }
}
