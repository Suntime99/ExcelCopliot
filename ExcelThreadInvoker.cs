using System;
using System.Threading;
using ExcelDna.Integration;

namespace ExcelCopilotAI
{
    /// <summary>
    /// Excel 主线程调用调度器：确保 COM 操作在 Excel 主线程上执行
    /// </summary>
    public static class ExcelThreadInvoker
    {
        private const int DefaultTimeoutMs = 60000;
        private static int? _excelMainThreadId;

        public static void InitializeOnExcelThread()
        {
            _excelMainThreadId = Thread.CurrentThread.ManagedThreadId;
        }

        public static bool IsOnExcelMainThread()
        {
            return _excelMainThreadId.HasValue &&
                   Thread.CurrentThread.ManagedThreadId == _excelMainThreadId.Value;
        }

        public static void Run(Action action, string tag = null, int timeoutMs = DefaultTimeoutMs)
        {
            if (action == null) throw new ArgumentNullException(nameof(action));
            if (!_excelMainThreadId.HasValue)
            {
                action();
                return;
            }
            if (IsOnExcelMainThread())
            {
                action();
                return;
            }

            Exception captured = null;
            using var done = new ManualResetEventSlim(false);
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { action(); }
                catch (Exception ex) { captured = ex; }
                finally { done.Set(); }
            });
            if (timeoutMs <= 0) timeoutMs = DefaultTimeoutMs;
            if (!done.Wait(timeoutMs))
            {
                throw new TimeoutException($"已请求切回 Excel 主线程执行，但等待超时（{timeoutMs}ms）。tag={tag ?? "<null>"}");
            }
            if (captured != null) throw new Exception("已切回 Excel 主线程执行，但发生异常", captured);
        }

        public static T Run<T>(Func<T> func, string tag = null, int timeoutMs = DefaultTimeoutMs)
        {
            if (func == null) throw new ArgumentNullException(nameof(func));
            if (!_excelMainThreadId.HasValue) return func();
            if (IsOnExcelMainThread()) return func();

            Exception captured = null;
            T result = default;
            using var done = new ManualResetEventSlim(false);
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { result = func(); }
                catch (Exception ex) { captured = ex; }
                finally { done.Set(); }
            });
            if (timeoutMs <= 0) timeoutMs = DefaultTimeoutMs;
            if (!done.Wait(timeoutMs))
            {
                throw new TimeoutException($"已请求切回 Excel 主线程执行，但等待超时（{timeoutMs}ms）。tag={tag ?? "<null>"}");
            }
            if (captured != null) throw new Exception("已切回 Excel 主线程执行，但发生异常", captured);
            return result;
        }
    }
}