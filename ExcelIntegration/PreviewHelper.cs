using System;
using ExcelCopilotAI;
using ExcelCopilotAI.WebView;

namespace ExcelCopilotAI.ExcelIntegration
{
    /// <summary>
    /// 预览工作表的通用 Apply/Cancel 操作（消除 ChartPreviewService 和 StylePreviewService 的重复代码）
    /// </summary>
    internal static class PreviewHelper
    {
        /// <summary>
        /// 将预览工作表重命名为正式名称（去掉"预览"后缀）
        /// </summary>
        public static string ApplyPreview(string previewSheetName, string prefix)
        {
            return ExcelThreadInvoker.Run(() =>
            {
                var app = ExcelObjectManager.GetExcelApplication();
                if (app == null) throw new Exception("无法获取 Excel 应用实例");
                var wb = app.ActiveWorkbook;
                if (wb == null) throw new Exception("请先打开一个工作簿");

                var ws = (Microsoft.Office.Interop.Excel.Worksheet)wb.Worksheets[previewSheetName];
                if (ws == null) throw new Exception($"未找到预览工作表: {previewSheetName}");

                string finalName = prefix + "_" + DateTime.Now.ToString("MMdd_HHmmss");
                try { ws.Name = finalName; }
                catch
                {
                    finalName = prefix + "_" + DateTime.Now.ToString("MMdd_HHmmss_fff");
                    ws.Name = finalName;
                }
                return finalName;
            }, tag: "PreviewHelper.ApplyPreview");
        }

        /// <summary>
        /// 删除预览工作表
        /// </summary>
        public static void CancelPreview(string previewSheetName)
        {
            ExcelThreadInvoker.Run(() =>
            {
                var app = ExcelObjectManager.GetExcelApplication();
                if (app == null) return;
                var wb = app.ActiveWorkbook;
                if (wb == null) return;

                try
                {
                    var ws = (Microsoft.Office.Interop.Excel.Worksheet)wb.Worksheets[previewSheetName];
                    if (ws != null) ws.Delete();
                }
                catch (Exception ex)
                {
                    AiHostLog.Warn("CancelPreview error: " + ex.Message);
                }
            }, tag: "PreviewHelper.CancelPreview");
        }
    }
}
