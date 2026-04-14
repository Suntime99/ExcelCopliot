using System;
using System.Collections.Generic;
using System.IO;

namespace ExcelCopilotAI.WebView
{
    /// <summary>
    /// Host 端日志服务（带日志轮转）
    /// </summary>
    internal static class AiHostLog
    {
        private static readonly object _lock = new object();
        private static readonly List<string> _buffer = new List<string>();
        private static readonly TimeSpan FlushInterval = TimeSpan.FromSeconds(1);
        private static DateTime _lastFlush = DateTime.UtcNow;
        private const long MaxLogSizeBytes = 5 * 1024 * 1024; // 5MB
        private static string _cachedPath;
        private static DateTime _pathCheckTime = DateTime.MinValue;

        private static string GetPath()
        {
            // 缓存路径，每分钟检查一次
            if (_cachedPath != null && (DateTime.UtcNow - _pathCheckTime).TotalMinutes < 1)
                return _cachedPath;

            try
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "ExcelCopilotAI");
                Directory.CreateDirectory(dir);
                _cachedPath = Path.Combine(dir, "AiHost.log");
                _pathCheckTime = DateTime.UtcNow;
                return _cachedPath;
            }
            catch
            {
                return "AiHost.log";
            }
        }

        public static void Info(string message)
        {
            WriteLog("INFO", message);
        }

        public static void Error(string message)
        {
            WriteLog("ERROR", message);
        }

        public static void Warn(string message)
        {
            WriteLog("WARN", message);
        }

        /// <summary>
        /// 强制刷盘（调试用）
        /// </summary>
        public static void Flush()
        {
            FlushBuffer();
        }

        private static void WriteLog(string level, string message)
        {
            try
            {
                string line = $"[{DateTime.Now:HH:mm:ss}] {level}: {message}";
                bool shouldFlush;
                lock (_lock)
                {
                    _buffer.Add(line);
                    shouldFlush = _buffer.Count >= 50 || (DateTime.UtcNow - _lastFlush) >= FlushInterval;
                }
                if (shouldFlush) FlushBuffer();
            }
            catch
            {
                // 日志写入失败不应影响主流程
            }
        }

        private static void FlushBuffer()
        {
            lock (_lock)
            {
                if (_buffer.Count == 0) return;
                string path = GetPath();
                RotateIfNeeded(path);
                try
                {
                    File.AppendAllLines(path, _buffer);
                }
                catch { /* 刷盘失败不影响主流程 */ }
                _buffer.Clear();
                _lastFlush = DateTime.UtcNow;
            }
        }

        /// <summary>
        /// 日志轮转：超过 5MB 时重命名为 .bak
        /// </summary>
        private static void RotateIfNeeded(string path)
        {
            try
            {
                if (!File.Exists(path)) return;
                var info = new FileInfo(path);
                if (info.Length > MaxLogSizeBytes)
                {
                    string bakPath = path + ".bak";
                    if (File.Exists(bakPath)) File.Delete(bakPath);
                    File.Move(path, bakPath);
                }
            }
            catch
            {
                // 轮转失败不影响主流程
            }
        }
    }
}
