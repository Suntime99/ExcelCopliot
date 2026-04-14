using System;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelCopilotAI;

namespace ExcelCopilotAI.ExcelIntegration
{
    internal static class ChartPreviewFromSheetService
    {
        public static (string sheetName, string chartType) CreatePreviewFromSheet(string sourceSheetName, string chartType, string title)
        {
            var excelApp = ExcelObjectManager.GetExcelApplication();
            if (excelApp == null) throw new Exception("无法获取 Excel 应用实例");

            sourceSheetName = (sourceSheetName ?? "").Trim();
            if (string.IsNullOrWhiteSpace(sourceSheetName)) throw new Exception("缺少 sourceSheetName");

            chartType = (chartType ?? "").Trim().ToLowerInvariant();
            if (string.IsNullOrWhiteSpace(chartType)) chartType = "line";

            return ExcelThreadInvoker.Run(() =>
            {
                Excel.Workbook wb = null;
                Excel.Worksheet src = null;
                Excel.Worksheet ws = null;
                Excel.Range used = null;
                Excel.Range dest = null;
                Excel.ChartObjects chartObjects = null;
                Excel.ChartObject co = null;
                Excel.Chart chart = null;
                Excel.Range used2 = null;
                try
                {
                    wb = excelApp.ActiveWorkbook;
                    if (wb == null) throw new Exception("请先打开一个工作簿");

                    try { src = (Excel.Worksheet)wb.Worksheets[sourceSheetName]; } catch { }
                    if (src == null) throw new Exception("未找到源工作表：" + sourceSheetName);

                    used = src.UsedRange;
                    if (used == null) throw new Exception("源工作表无数据");

                    int rows = used.Rows.Count;
                    int cols = used.Columns.Count;
                    if (rows <= 1 || cols <= 1) throw new Exception("数据区域过小，无法生成图表");

                    ws = (Excel.Worksheet)wb.Worksheets.Add();
                    string name = ExcelHelper.GenerateSheetName("图表预览");
                    ExcelHelper.TrySetSheetName(ws, name);

                    dest = ws.Range["A1"].Resize[rows, cols];
                    dest.Value2 = used.Value2;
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

                    return (ws.Name, chartType);
                }
                finally
                {
                    ExcelObjectManager.ReleaseExcelObjects(chart, used2, co, chartObjects, dest, used, ws, src, wb);
                }
            }, tag: "ChartPreviewFromSheetService.CreatePreviewFromSheet");
        }
    }
}
