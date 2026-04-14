using System;
using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelCopilotAI;
using ExcelCopilotAI.WebView;

namespace ExcelCopilotAI.ExcelIntegration
{
    internal static class TableWriterService
    {
        public static string WriteNewWorksheet(
            string title,
            string preferredSheetName,
            IList<string> headers,
            IList<IList<object>> rows,
            IList<string> numberFormats = null,
            bool autoFilter = true)
        {
            var excelApp = ExcelObjectManager.GetExcelApplication();
            if (excelApp == null) throw new Exception("无法获取 Excel 应用实例");

            return ExcelThreadInvoker.Run(() =>
            {
                Excel.Workbook wb = null;
                Excel.Worksheet ws = null;
                Excel.Range dest = null;
                Excel.Range hdr = null;
                try
                {
                    wb = excelApp.ActiveWorkbook;
                    if (wb == null) throw new Exception("请先打开一个工作簿");

                    ws = (Excel.Worksheet)wb.Worksheets.Add();
                    string name = string.IsNullOrWhiteSpace(preferredSheetName)
                        ? ExcelHelper.GenerateSheetName("AI表格")
                        : preferredSheetName.Trim();
                    ExcelHelper.TrySetSheetName(ws, name);

                    int cols = headers?.Count ?? 0;
                    int dataRows = rows?.Count ?? 0;
                    if (cols <= 0) throw new Exception("headers 为空");

                    int totalRows = 1 + dataRows;
                    var arr = new object[totalRows, cols];
                    for (int c = 0; c < cols; c++)
                        arr[0, c] = headers[c] ?? "";

                    for (int r = 0; r < dataRows; r++)
                    {
                        var row = rows[r];
                        for (int c = 0; c < cols; c++)
                        {
                            object v = "";
                            if (row != null && c < row.Count) v = row[c] ?? "";
                            arr[1 + r, c] = v;
                        }
                    }

                    dest = ws.Range["A1"].Resize[totalRows, cols];
                    dest.Value2 = arr;

                    OfficeTableStyler.Apply(ws, totalRows, cols, title);

                    try
                    {
                        if (numberFormats != null && numberFormats.Count > 0)
                        {
                            for (int c = 0; c < cols; c++)
                            {
                                if (c >= numberFormats.Count) break;
                                string fmt = numberFormats[c];
                                if (string.IsNullOrWhiteSpace(fmt)) continue;
                                var colRange = ws.Columns[c + 1];
                                colRange.NumberFormat = fmt;
                                ExcelObjectManager.ReleaseExcelObjects(colRange);
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        AiHostLog.Warn("TableWriter numberFormats error: " + ex.Message);
                    }

                    try
                    {
                        if (autoFilter)
                        {
                            hdr = ws.Range["A1"].Resize[1, cols];
                            hdr.AutoFilter();
                        }
                    }
                    catch (Exception ex)
                    {
                        AiHostLog.Warn("TableWriter autoFilter error: " + ex.Message);
                    }

                    return ws.Name;
                }
                finally
                {
                    ExcelObjectManager.ReleaseExcelObjects(hdr, dest, ws, wb);
                }
            }, tag: "TableWriterService.WriteNewWorksheet");
        }
    }
}
