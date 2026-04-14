using System;
using ExcelDna.Integration.CustomUI;
using System.Windows.Forms;

namespace ExcelCopilotAI.WebView
{
    /// <summary>
    /// Excel-DNA CustomTaskPane 管理器（单例）
    /// 管理侧边栏与独立窗口的互斥显示
    /// </summary>
    public static class AiPaneManager
    {
        private static readonly object _lock = new object();
        private static CustomTaskPane _pane;
        private static AiChatWindow _window;
        private const string PaneTitle = "AI";
        private const int DefaultPaneWidth = 420;

        internal static void NotifyWindowClosed(AiChatWindow w)
        {
            lock (_lock)
            {
                try
                {
                    if (_window == w) _window = null;
                }
                catch (Exception ex)
                {
                    AiHostLog.Warn("NotifyWindowClosed error: " + ex.Message);
                }
            }
        }

        private static void CloseWindowIfAny()
        {
            lock (_lock)
            {
                try
                {
                    if (_window != null && !_window.IsDisposed)
                    {
                        _window.Close();
                    }
                }
                catch (Exception ex)
                {
                    AiHostLog.Warn("CloseWindowIfAny error: " + ex.Message);
                }
                finally
                {
                    _window = null;
                }
            }
        }

        private static void HidePaneIfAny()
        {
            lock (_lock)
            {
                try
                {
                    if (_pane != null) _pane.Visible = false;
                }
                catch (Exception ex)
                {
                    AiHostLog.Warn("HidePaneIfAny error: " + ex.Message);
                }
            }
        }

        /// <summary>
        /// 切换侧边栏显示/隐藏（同时关闭独立窗口）
        /// </summary>
        public static void Toggle()
        {
            lock (_lock)
            {
                try
                {
                    // 互斥：显示侧边栏时关闭独立窗口
                    CloseWindowIfAny();

                    if (_pane == null)
                    {
                        var ui = new AiChatPane();
                        _pane = CustomTaskPaneFactory.CreateCustomTaskPane(ui, PaneTitle);
                        _pane.Width = DefaultPaneWidth;
                        _pane.Visible = true;
                        return;
                    }

                    _pane.Visible = !_pane.Visible;
                }
                catch (Exception ex)
                {
                    AiHostLog.Error("Toggle error: " + ex.Message);
                }
            }
        }

        /// <summary>
        /// 打开独立窗口（同时隐藏侧边栏）
        /// </summary>
        public static void OpenIndependentWindow()
        {
            lock (_lock)
            {
                try
                {
                    // 互斥：打开独立窗口时隐藏侧边栏
                    HidePaneIfAny();

                    if (_window == null || _window.IsDisposed)
                    {
                        _window = new AiChatWindow();
                        _window.Show();
                        return;
                    }
                    _window.WindowState = FormWindowState.Normal;
                    _window.Activate();
                }
                catch (Exception ex)
                {
                    AiHostLog.Error("OpenIndependentWindow error: " + ex.Message);
                }
            }
        }

        /// <summary>
        /// 确保侧边栏显示（同时关闭独立窗口）
        /// </summary>
        public static void OpenAll()
        {
            lock (_lock)
            {
                // 互斥策略：优先打开侧边栏（并确保独立窗口关闭）
                CloseWindowIfAny();
                try
                {
                    if (_pane == null)
                    {
                        var ui = new AiChatPane();
                        _pane = CustomTaskPaneFactory.CreateCustomTaskPane(ui, PaneTitle);
                        _pane.Width = DefaultPaneWidth;
                    }
                    _pane.Visible = true;
                }
                catch (Exception ex)
                {
                    AiHostLog.Error("OpenAll error: " + ex.Message);
                }
            }
        }
    }
}
