using System;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelCopilotAI.ExcelIntegration
{
    /// <summary>
    /// Excel 操作公共工具类（消除重复代码）
    /// </summary>
    internal static class ExcelHelper
    {
        /// <summary>默认字体名称</summary>
        public const string DefaultFontName = "Microsoft YaHei UI";
        /// <summary>默认正文字号</summary>
        public const int DefaultFontSize = 9;
        /// <summary>默认标题字号</summary>
        public const int DefaultTitleFontSize = 11;
        /// <summary>默认报告标题字号</summary>
        public const int DefaultReportTitleFontSize = 14;

        /// <summary>
        /// 安全查找工作表
        /// </summary>
        public static Excel.Worksheet FindSheet(Excel.Workbook wb, string name)
        {
            if (wb == null || string.IsNullOrWhiteSpace(name)) return null;
            try { return (Excel.Worksheet)wb.Worksheets[name]; }
            catch { /* 找不到工作表是正常情况 */ return null; }
        }

        /// <summary>
        /// 将字符串映射为 Excel 图表类型
        /// </summary>
        public static Excel.XlChartType MapChartType(string chartType)
        {
            switch ((chartType ?? "").Trim().ToLowerInvariant())
            {
                case "column":
                    return Excel.XlChartType.xlColumnClustered;
                case "bar":
                    return Excel.XlChartType.xlBarClustered;
                case "pie":
                    return Excel.XlChartType.xlPie;
                case "scatter":
                    return Excel.XlChartType.xlXYScatter;
                case "line":
                default:
                    return Excel.XlChartType.xlLineMarkers;
            }
        }

        /// <summary>
        /// 生成带时间戳的工作表名称，自动处理重名冲突
        /// </summary>
        public static string GenerateSheetName(string prefix)
        {
            string baseName = prefix + "_" + DateTime.Now.ToString("MMdd_HHmmss");
            return baseName;
        }

        /// <summary>
        /// 安全设置工作表名称
        /// </summary>
        public static bool TrySetSheetName(Excel.Worksheet ws, string name)
        {
            if (ws == null || string.IsNullOrWhiteSpace(name)) return false;
            try { ws.Name = name; return true; }
            catch { /* 设置工作表名称失败是正常情况 */ return false; }
        }
    }
}
