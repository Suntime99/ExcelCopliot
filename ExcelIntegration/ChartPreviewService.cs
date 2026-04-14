using System;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelCopilotAI;
using ExcelCopilotAI.WebView;

namespace ExcelCopilotAI.ExcelIntegration
{
    internal static class ChartPreviewService
    {
        internal static (string sheetName, string chartType) CreatePreviewFromSelection(string chartType, string title)
        {
            var excelApp = ExcelObjectManager.GetExcelApplication();
            if (excelApp == null) throw new Exception("无法获取 Excel 应用实例");

            chartType = (chartType ?? "").Trim().ToLowerInvariant();
            if (string.IsNullOrWhiteSpace(chartType)) chartType = "line";

            return ExcelThreadInvoker.Run(() =>
            {
                Excel.Workbook wb = null;
                Excel.Worksheet ws = null;
                Excel.Range sel = null;
                Excel.Range srcRange = null;
                Excel.Range dest = null;
                Excel.ChartObjects chartObjects = null;
                Excel.ChartObject co = null;
                Excel.Chart chart = null;
                Excel.Range used2 = null;
                try
                {
                    wb = excelApp.ActiveWorkbook;
                    if (wb == null) throw new Exception("请先打开一个工作簿");

                    sel = excelApp.Selection as Excel.Range;
                    if (sel == null) throw new Exception("请先选择一块数据区域");

                    try { srcRange = sel.CurrentRegion; } catch { srcRange = sel; }
                    if (srcRange == null) throw new Exception("无法读取选择区域");

                    ws = (Excel.Worksheet)wb.Worksheets.Add();
                    string name = ExcelHelper.GenerateSheetName("图表预览");
                    ExcelHelper.TrySetSheetName(ws, name);

                    object v = srcRange.Value2;
                    int rows = srcRange.Rows.Count;
                    int cols = srcRange.Columns.Count;
                    dest = ws.Range["A1"].Resize[rows, cols];
                    dest.Value2 = v;
                    try
                    {
                        dest.Font.Name = "Microsoft YaHei UI";
                        dest.Font.Size = 9;
                        ws.Rows["1"].Font.Bold = true;
                        ws.Rows["1"].RowHeight = 18;
                    }
                    catch { }
                    try { ws.Columns.AutoFit(); } catch { }

                    chartObjects = (Excel.ChartObjects)ws.ChartObjects();
                    co = chartObjects.Add(20, 20, 620, 360);
                    chart = co.Chart;
                    chart.ChartType = ExcelHelper.MapChartType(chartType);
                    used2 = ws.Range["A1"].CurrentRegion;
                    chart.SetSourceData(used2);
                    if (!string.IsNullOrWhiteSpace(title))
                    {
                        chart.HasTitle = true;
                        chart.ChartTitle.Text = title;
                    }
                    try { ws.Range["A1"].Resize[1, cols].Font.Bold = true; } catch { }

                    return (ws.Name, chartType);
                }
                finally
                {
                    ExcelObjectManager.ReleaseExcelObjects(chart, used2, co, chartObjects, dest, srcRange, sel, ws, wb);
                }
            }, tag: "ChartPreviewService.CreatePreviewFromSelection");
        }

        internal static string ChartApplyPreview(string previewSheetName)
        {
            return PreviewHelper.ApplyPreview(previewSheetName, "图表");
        }

        internal static void ChartCancelPreview(string previewSheetName)
        {
            PreviewHelper.CancelPreview(previewSheetName);
        }
    }
}
