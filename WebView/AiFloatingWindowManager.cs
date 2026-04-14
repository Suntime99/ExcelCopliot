using System;
using System.Windows.Forms;
using ExcelCopilotAI.AI;

namespace ExcelCopilotAI.WebView
{
    /// <summary>
    /// 浮动窗口管理（单例，避免多开）
    /// </summary>
    public static class AiFloatingWindowManager
    {
        private static AiFloatingWindow _window;
        private static readonly object _lock = new object();

        public static void Show(bool analyzeSelection = false)
        {
            try
            {
                if (analyzeSelection)
                    AiAutoActionService.RequestAnalyzeSelection();

                lock (_lock)
                {
                    if (_window == null || _window.IsDisposed)
                    {
                        _window = new AiFloatingWindow();
                        _window.FormClosed += (_, __) =>
                        {
                            try { _window.Dispose(); } catch (Exception ex) { AiHostLog.Warn("AiFloatingWindowManager dispose error: " + ex.Message); }
                            _window = null;
                        };
                        _window.Show();
                    }
                    else
                    {
                        if (!_window.Visible) _window.Show();
                        _window.WindowState = FormWindowState.Normal;
                        _window.Activate();
                    }
                }
            }
            catch (Exception ex)
            {
                try
                {
                    MessageBox.Show("打开 Excel Copilot 窗口失败：\n" + ex.Message, "Excel Copilot", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                catch (Exception ex2) { AiHostLog.Warn("AiFloatingWindowManager MessageBox error: " + ex2.Message); }
            }
        }
    }
}
