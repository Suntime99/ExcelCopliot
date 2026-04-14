using System;
using ExcelDna.Integration;
using System.Runtime.InteropServices;

namespace ExcelCopilotAI
{
    /// <summary>
    /// Excel-DNA 占位函数类（用于未来扩展 Ribbon 图标等）
    /// </summary>
    [ComVisible(true)]
    public class AddInFunctions
    {
        public void ShowExcelIconsForm()
        {
        }
    }

    /// <summary>
    /// Excel Copilot AI 插件入口
    /// </summary>
    public class ExcelCopilotAI : IExcelAddIn
    {
        public void AutoOpen()
        {
            try
            {
                try
                {
                    ExcelAsyncUtil.Initialize();
                }
                catch (Exception ex)
                {
                    WebView.AiHostLog.Warn("ExcelAsyncUtil.Initialize failed: " + ex.Message);
                }

                ExcelThreadInvoker.InitializeOnExcelThread();

                WebView.AiHostLog.Info("Excel Copilot AI Add-In loading...");

                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try
                    {
                        var excelApp = ExcelObjectManager.GetExcelApplication();
                        SpotlightManager.Initialize(excelApp);
                        UiDynamicRefreshManager.Initialize();

                        if (PersonalizationManager.EnableAutoLoad)
                        {
                            WebView.AiHostLog.Info("AutoLoad enabled: Add-in features initialized.");
                        }
                    }
                    catch (Exception ex2)
                    {
                        WebView.AiHostLog.Error("AutoOpen deferred init error: " + ex2.Message);
                    }
                });
            }
            catch (Exception ex)
            {
                WebView.AiHostLog.Error("AutoOpen error: " + ex.Message);
            }
        }

        public void AutoClose()
        {
            try
            {
                SpotlightManager.IsEnabled = false;
                WebView.AiHostLog.Info("Excel Copilot AI Add-In unloaded.");
            }
            catch (Exception ex)
            {
                WebView.AiHostLog.Error("AutoClose error: " + ex.Message);
            }
        }
    }
}
