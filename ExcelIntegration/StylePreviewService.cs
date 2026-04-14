using System;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelCopilotAI;
using ExcelCopilotAI.WebView;

namespace ExcelCopilotAI.ExcelIntegration
{
    internal static class StylePreviewService
    {
        internal static string CreatePreviewFromSelection(string title)
        {
            var excelApp = ExcelObjectManager.GetExcelApplication();
            if (excelApp == null) throw new Exception("无法获取 Excel 应用实例");

            return ExcelThreadInvoker.Run(() =>
            {
                Excel.Workbook wb = null;
                Excel.Worksheet ws = null;
                Excel.Range sel = null;
                Excel.Range srcRange = null;
                Excel.Range dest = null;
                try
                {
                    wb = excelApp.ActiveWorkbook;
                    if (wb == null) throw new Exception("请先打开一个工作簿");

                    sel = excelApp.Selection as Excel.Range;
                    if (sel == null) throw new Exception("请先选择一块数据区域");

                    try { srcRange = sel.CurrentRegion; } catch { srcRange = sel; }
                    if (srcRange == null) throw new Exception("无法读取选择区域");

                    ws = (Excel.Worksheet)wb.Worksheets.Add();
                    string name = ExcelHelper.GenerateSheetName("美化预览");
                    ExcelHelper.TrySetSheetName(ws, name);

                    object v = srcRange.Value2;
                    int rows = srcRange.Rows.Count;
                    int cols = srcRange.Columns.Count;
                    dest = ws.Range["A1"].Resize[rows, cols];
                    dest.Value2 = v;

                    OfficeTableStyler.Apply(ws, rows, cols, title);
                    return ws.Name;
                }
                finally
                {
                    ExcelObjectManager.ReleaseExcelObjects(dest, srcRange, sel, ws, wb);
                }
            }, tag: "StylePreviewService.CreatePreviewFromSelection");
        }

        internal static string StyleApplyPreview(string previewSheetName)
        {
            return PreviewHelper.ApplyPreview(previewSheetName, "美化");
        }

        internal static void StyleCancelPreview(string previewSheetName)
        {
            PreviewHelper.CancelPreview(previewSheetName);
        }
    }
}
