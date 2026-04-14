using System;
using System.Text;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelCopilotAI;
using ExcelCopilotAI.WebView;

namespace ExcelCopilotAI.ExcelIntegration
{
    /// <summary>
    /// 选区上下文服务：获取当前 Excel 选区的数据信息
    /// </summary>
    internal static class SelectionContextService
    {
        private const int DefaultMaxRows = 50;
        private const int DefaultMaxCols = 20;
        private const int DefaultMaxChars = 20000;

        internal static object GetSelectionContext(int maxRows = DefaultMaxRows, int maxCols = DefaultMaxCols, int maxChars = DefaultMaxChars)
        {
            var app = ExcelObjectManager.GetExcelApplication();
            if (app == null) throw new Exception("无法获取 Excel 应用实例");

            return ExcelThreadInvoker.Run(() =>
            {
                Excel.Range sel = null;
                Excel.Range rg = null;
                try
                {
                    sel = app.Selection as Excel.Range;
                    if (sel == null) throw new Exception("请先选择一块数据区域");
                    try { rg = sel.CurrentRegion; } catch (Exception ex) { AiHostLog.Warn("SelectionContextService: CurrentRegion failed, using selection: " + ex.Message); rg = sel; }

                    int rows = Math.Min(rg.Rows.Count, maxRows);
                    int cols = Math.Min(rg.Columns.Count, maxCols);
                    var clip = rg.Resize[rows, cols];
                    object v = clip.Value2;

                    string tsv = BuildTsv(v, rows, cols, maxChars);
                    string header = ExtractHeader(v, cols);
                    string address = "";
                    try { address = rg.Address[ReferenceStyle: Excel.XlReferenceStyle.xlA1]; } catch (Exception ex) { AiHostLog.Warn("SelectionContextService: get Address failed: " + ex.Message); }

                    return new
                    {
                        address,
                        rows = rg.Rows.Count,
                        cols = rg.Columns.Count,
                        previewRows = rows,
                        previewCols = cols,
                        previewTsv = tsv,
                        header = header,
                        truncated = (rg.Rows.Count > rows) || (rg.Columns.Count > cols) || (tsv?.Length ?? 0) >= maxChars
                    };
                }
                finally
                {
                    ExcelObjectManager.ReleaseExcelObjects(rg, sel);
                }
            }, tag: "SelectionContextService.GetSelectionContext");
        }

        private static string ExtractHeader(object value2, int cols)
        {
            try
            {
                if (value2 is object[,] arr)
                {
                    var sb = new StringBuilder();
                    for (int c = 1; c <= cols; c++)
                    {
                        if (c > 1) sb.Append(" | ");
                        var cell = arr[1, c];
                        string s = cell == null ? "" : cell.ToString();
                        s = s.Replace("\r", " ").Replace("\n", " ").Replace("\t", " ");
                        sb.Append(s);
                    }
                    return sb.ToString();
                }
            }
            catch (Exception ex) { AiHostLog.Warn("ExtractHeader error: " + ex.Message); }
            return "";
        }

        private static string BuildTsv(object value2, int rows, int cols, int maxChars)
        {
            var sb = new StringBuilder();
            try
            {
                if (value2 is object[,] arr)
                {
                    for (int r = 1; r <= rows; r++)
                    {
                        for (int c = 1; c <= cols; c++)
                        {
                            if (c > 1) sb.Append('\t');
                            var cell = arr[r, c];
                            string s = cell == null ? "" : cell.ToString();
                            s = s.Replace("\r", " ").Replace("\n", " ").Replace("\t", " ");
                            sb.Append(s);
                        }
                        sb.AppendLine();
                        if (sb.Length >= maxChars) break;
                    }
                }
                else
                {
                    sb.Append(value2?.ToString() ?? "");
                }
            }
            catch (Exception ex)
            {
                AiHostLog.Warn("BuildTsv error: " + ex.Message);
                sb.Append("");
            }
            if (sb.Length > maxChars) sb.Length = maxChars;
            return sb.ToString();
        }
    }
}