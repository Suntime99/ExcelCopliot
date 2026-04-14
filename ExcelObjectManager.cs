using System;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using Microsoft.Office.Interop.Excel;
using ExcelCopilotAI.WebView;

namespace ExcelCopilotAI
{
    /// <summary>
    /// Excel COM 对象管理器：获取/缓存/释放 Excel Application 和 COM 对象
    /// </summary>
    public static class ExcelObjectManager
    {
        private static volatile Application _cachedApplication;

        /// <summary>
        /// 获取 Excel Application 实例（优先使用 ExcelDnaUtil 获取宿主实例）
        /// </summary>
        public static Application GetExcelApplication()
        {
            if (_cachedApplication != null)
            {
                try
                {
                    var _ = _cachedApplication.Version;
                    return _cachedApplication;
                }
                catch (Exception ex)
                {
                    AiHostLog.Warn("ExcelObjectManager: cached Application invalid, reason: " + ex.Message);
                    _cachedApplication = null;
                }
            }

            try
            {
                // 优先使用 ExcelDnaUtil 获取宿主 Excel Application
                _cachedApplication = ExcelDnaUtil.Application as Application;
                if (_cachedApplication != null)
                    return _cachedApplication;
            }
            catch (Exception ex)
            {
                AiHostLog.Warn("ExcelObjectManager: ExcelDnaUtil.Application failed, reason: " + ex.Message);
            }

            try
            {
                // 回退：通过 Marshal 获取正在运行的 Excel 实例
                _cachedApplication = Marshal.GetActiveObject("Excel.Application") as Application;
                if (_cachedApplication != null)
                    return _cachedApplication;
            }
            catch (Exception ex)
            {
                AiHostLog.Warn("ExcelObjectManager: GetActiveObject failed, reason: " + ex.Message);
            }

            AiHostLog.Error("ExcelObjectManager: unable to obtain Excel Application instance");
            return null;
        }

        /// <summary>
        /// 获取当前活动工作簿
        /// </summary>
        public static Workbook GetActiveWorkbook()
        {
            try
            {
                var app = GetExcelApplication();
                return app?.ActiveWorkbook;
            }
            catch (Exception ex)
            {
                AiHostLog.Warn("ExcelObjectManager.GetActiveWorkbook error: " + ex.Message);
                return null;
            }
        }

        /// <summary>
        /// 获取当前活动工作表
        /// </summary>
        public static Worksheet GetActiveWorksheet()
        {
            try
            {
                var app = GetExcelApplication();
                return app?.ActiveSheet as Worksheet;
            }
            catch (Exception ex)
            {
                AiHostLog.Warn("ExcelObjectManager.GetActiveWorksheet error: " + ex.Message);
                return null;
            }
        }

        /// <summary>
        /// 显式释放 COM 对象，防止 Excel 进程残留
        /// </summary>
        public static void ReleaseExcelObjects(params object[] objs)
        {
            if (objs == null) return;
            foreach (var obj in objs)
            {
                try
                {
                    if (obj != null)
                    {
                        Marshal.ReleaseComObject(obj);
                    }
                }
                catch (Exception ex) { AiHostLog.Warn("ReleaseExcelObjects error: " + ex.Message); }
            }
        }
    }
}
