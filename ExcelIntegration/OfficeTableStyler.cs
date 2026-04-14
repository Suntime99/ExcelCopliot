using System;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelCopilotAI;
using ExcelCopilotAI.WebView;

namespace ExcelCopilotAI.ExcelIntegration
{
    /// <summary>
    /// Office 表格样式美化器：应用蓝色主题表头、斑马纹、边框等
    /// </summary>
    internal static class OfficeTableStyler
    {
        // 主题色常量
        private static readonly int TitleBackColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(0, 120, 212));
        private static readonly int TitleTextColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White);
        private static readonly int ZebraStripeColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(249, 250, 251));
        private static readonly int BorderColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(229, 231, 235));

        public static void Apply(Excel.Worksheet ws, int rows, int cols, string title)
        {
            if (ws == null) return;
            Excel.Range used = null;
            Excel.Range header = null;
            Excel.Range body = null;
            Excel.Range titleCell = null;
            try
            {
                used = ws.Range["A1"].Resize[rows, cols];
                used.Font.Name = "Microsoft YaHei UI";
                used.Font.Size = 9;
                used.VerticalAlignment = Excel.XlVAlign.xlVAlignTop;
                used.WrapText = true;

                bool hasTitle = !string.IsNullOrWhiteSpace(title);
                if (hasTitle)
                {
                    ws.Rows["1"].Insert();
                    titleCell = ws.Range["A1"];
                    titleCell.Value2 = title.Trim();
                    titleCell.Font.Bold = true;
                    titleCell.Font.Size = 11;
                    titleCell.Font.Color = TitleTextColor;
                    titleCell.Interior.Color = TitleBackColor;
                    titleCell.RowHeight = 22;
                    try { ws.Range["A1"].Resize[1, cols].Merge(); } catch (Exception ex) { AiHostLog.Warn("OfficeTableStyler: merge title cells failed: " + ex.Message); }
                    used = ws.Range["A2"].Resize[rows, cols];
                }

                header = used.Rows[1];
                header.Font.Bold = true;
                header.Font.Size = 11;
                header.Font.Color = TitleTextColor;
                header.Interior.Color = TitleBackColor;
                header.HorizontalAlignment = Excel.XlHAlign.xlHAlignLeft;

                if (rows > 1)
                {
                    body = used.Offset[1, 0].Resize[rows - 1, cols];
                    Excel.Range bodyRow = null;
                    try
                    {
                        for (int r = 1; r <= rows - 1; r++)
                        {
                            if (r % 2 == 0)
                            {
                                bodyRow = body.Rows[r];
                                bodyRow.Interior.Color = ZebraStripeColor;
                                ExcelObjectManager.ReleaseExcelObjects(bodyRow);
                                bodyRow = null;
                            }
                        }
                    }
                    finally
                    {
                        ExcelObjectManager.ReleaseExcelObjects(bodyRow);
                    }
                }

                used.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                used.Borders.Color = BorderColor;
                used.Borders.Weight = Excel.XlBorderWeight.xlThin;

                try
                {
                    ws.Activate();
                    ws.Application.ActiveWindow.SplitRow = hasTitle ? 2 : 1;
                    ws.Application.ActiveWindow.FreezePanes = true;
                }
                catch (Exception ex) { AiHostLog.Warn("OfficeTableStyler: freeze panes failed: " + ex.Message); }

                try { ws.Columns.AutoFit(); } catch (Exception ex) { AiHostLog.Warn("OfficeTableStyler: AutoFit failed: " + ex.Message); }
            }
            finally
            {
                ExcelObjectManager.ReleaseExcelObjects(titleCell, body, header, used);
            }
        }
    }
}