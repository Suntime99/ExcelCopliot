using System;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelCopilotAI;

namespace ExcelCopilotAI.ExcelIntegration
{
    internal static class AiReportWriter
    {
        private const int DefaultColumnWidth = 120;
        private const int TitleRowHeight = 24;

        internal static string WriteNewWorksheet(string title, string content)
        {
            if (string.IsNullOrWhiteSpace(content))
                throw new ArgumentException("报告内容不能为空", nameof(content));

            var excelApp = ExcelObjectManager.GetExcelApplication();
            if (excelApp == null) throw new Exception("无法获取 Excel 应用实例");

            return ExcelThreadInvoker.Run(() =>
            {
                Excel.Workbook wb = null;
                Excel.Worksheet ws = null;
                Excel.Range rTitle = null;
                Excel.Range rBody = null;
                try
                {
                    wb = excelApp.ActiveWorkbook;
                    if (wb == null) throw new Exception("请先打开一个工作簿");

                    ws = (Excel.Worksheet)wb.Worksheets.Add();
                    string name = ExcelHelper.GenerateSheetName("AI报告");
                    ExcelHelper.TrySetSheetName(ws, name);

                    title = string.IsNullOrWhiteSpace(title) ? "AI 报告" : title;

                    rTitle = ws.Range["A1"];
                    rTitle.Value2 = title;
                    rTitle.Font.Bold = true;
                    rTitle.Font.Size = 14;
                    rTitle.Font.Name = "Microsoft YaHei UI";

                    rBody = ws.Range["A3"];
                    rBody.Value2 = content;
                    rBody.WrapText = true;
                    rBody.Font.Name = "Microsoft YaHei UI";
                    rBody.Font.Size = 9;

                    ws.Columns["A"].ColumnWidth = DefaultColumnWidth;
                    ws.Rows["1"].RowHeight = TitleRowHeight;

                    return ws.Name;
                }
                finally
                {
                    ExcelObjectManager.ReleaseExcelObjects(rBody, rTitle, ws, wb);
                }
            }, tag: "AiReportWriter.WriteNewWorksheet");
        }
    }
}
