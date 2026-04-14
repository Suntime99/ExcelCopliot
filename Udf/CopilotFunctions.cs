using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using ExcelDna.Integration;
using ExcelCopilotAI.AI;
using ExcelCopilotAI.WebView;

namespace ExcelCopilotAI.Udf
{
    /// <summary>
    /// Excel 自定义函数：=COPILOT(prompt, mode, range)
    /// </summary>
    public static class CopilotFunctions
    {
        private static readonly OpenAICompatibleProvider _provider = new OpenAICompatibleProvider();
        private static readonly ConcurrentDictionary<string, (string value, DateTime expiresUtc)> _cache = new();
        private static readonly ConcurrentDictionary<string, DateTime> _lastCall = new();
        private static readonly ConcurrentDictionary<string, List<ChatMessage>> _history = new();

        // 缓存清理定时器（每小时清理一次过期缓存）
        private static readonly Timer _cleanupTimer = new Timer(_ => CleanupCache(), null, TimeSpan.FromHours(1), TimeSpan.FromHours(1));

        [ExcelFunction(
            Name = "COPILOT",
            Description = "Excel AI 函数：COPILOT(prompt, mode, range)。mode: text/json/formula；range 可选用于上下文",
            Category = "Excel Copilot AI",
            IsThreadSafe = true)]
        public static object COPILOT(
            [ExcelArgument(Name = "prompt", Description = "提问/指令")] object prompt,
            [ExcelArgument(Name = "mode", Description = "text/json/formula（可选）")] object mode,
            [ExcelArgument(Name = "range", Description = "上下文区域（可选）")] object range)
        {
            string p = ToText(prompt).Trim();
            if (string.IsNullOrWhiteSpace(p)) return "";

            string m = ToText(mode).Trim().ToLowerInvariant();
            if (string.IsNullOrWhiteSpace(m) || m == "missing") m = "text";

            string callerKey = GetCallerKey();

            var settings = AiSettingsService.Load();
            string cfgErr = settings.ValidateForRun();
            if (!string.IsNullOrWhiteSpace(cfgErr)) return "#CONFIG " + cfgErr;

            // 速率限制（非阻塞：如果距离上次调用太近，返回提示而非阻塞等待）
            int rateMs = Math.Max(0, settings.UdfRateLimitMs);
            if (rateMs > 0 && !string.IsNullOrWhiteSpace(callerKey))
            {
                var now = DateTime.UtcNow;
                var last = _lastCall.GetOrAdd(callerKey, _ => DateTime.MinValue);
                var elapsed = (int)(now - last).TotalMilliseconds;
                if (elapsed < rateMs)
                {
                    int waitSec = (rateMs - elapsed + 999) / 1000;
                    return $"#RATE_LIMIT 请等待 {waitSec} 秒后重试";
                }
                _lastCall[callerKey] = now;
            }

            // 构建上下文
            string ctxTsv = BuildContextTsv(range, settings.UdfContextMaxRows, settings.UdfContextMaxCols, settings.UdfContextMaxChars, out bool truncated);
            string userText = p;
            if (!string.IsNullOrWhiteSpace(ctxTsv))
            {
                userText += "\n\n[选区数据]\n" + ctxTsv;
                if (truncated) userText += "\n[提示] 选区数据过大，已截断";
            }

            string templateId = m switch
            {
                "json" => "writeback_json",
                "formula" => "writeback_formula",
                _ => "writeback_text"
            };

            // 缓存检查
            int ttl = Math.Max(0, settings.UdfCacheTtlSeconds);
            string cacheKey = BuildCacheKey(settings, templateId, userText);
            if (ttl > 0 && _cache.TryGetValue(cacheKey, out var hit) && hit.expiresUtc > DateTime.UtcNow)
                return hit.value;

            using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(120));

            return ExcelAsyncUtil.Run("COPILOT", new object[] { p, m, ctxTsv }, () =>
            {
                try
                {
                    IReadOnlyList<ChatMessage> history = null;
                    if (settings.UdfHistoryEnabled && !string.IsNullOrWhiteSpace(callerKey))
                    {
                        var list = _history.GetOrAdd(callerKey, _ => new List<ChatMessage>());
                        lock (list)
                        {
                            history = new List<ChatMessage>(list);
                        }
                    }

                    var sys = AiSettingsService.ResolveSystemPrompt(settings, templateId);
                    var msgs = new List<ChatMessage>();
                    if (!string.IsNullOrWhiteSpace(sys)) msgs.Add(new ChatMessage { Role = "system", Content = sys });
                    if (history != null) msgs.AddRange(history);

                    string full = null;
                    Exception err = null;
                    var tcs = new System.Threading.Tasks.TaskCompletionSource<bool>();

                    _ = _provider.RunAsync(
                        settings,
                        userText,
                        stream: false,
                        onDelta: _ => { },
                        onDone: x => { full = x; tcs.TrySetResult(true); },
                        onError: e => { err = new Exception(e); tcs.TrySetResult(true); },
                        ct: cts.Token,
                        history: msgs);

                    tcs.Task.GetAwaiter().GetResult();

                    if (err != null) return "#ERR " + err.Message;
                    string ans = (full ?? "").Trim();

                    if (m == "formula")
                    {
                        if (!ans.StartsWith("=")) ans = "=" + ans.TrimStart('=');
                    }

                    if (ttl > 0)
                        _cache[cacheKey] = (ans, DateTime.UtcNow.AddSeconds(ttl));

                    // 更新历史
                    if (settings.UdfHistoryEnabled && !string.IsNullOrWhiteSpace(callerKey))
                    {
                        var list = _history.GetOrAdd(callerKey, _ => new List<ChatMessage>());
                        lock (list)
                        {
                            list.Add(new ChatMessage { Role = "user", Content = userText });
                            list.Add(new ChatMessage { Role = "assistant", Content = ans });
                            TrimHistory(list, settings.UdfHistoryMaxMessages, settings.UdfHistoryMaxChars);
                        }
                    }

                    return ans;
                }
                catch (Exception ex)
                {
                    return "#ERR " + ex.Message;
                }
            });
        }

        /// <summary>
        /// 清理过期缓存和历史记录
        /// </summary>
        private static void CleanupCache()
        {
            try
            {
                var now = DateTime.UtcNow;
                var expiredKeys = new List<string>();
                foreach (var kv in _cache)
                {
                    if (kv.Value.expiresUtc <= now)
                        expiredKeys.Add(kv.Key);
                }
                foreach (var key in expiredKeys)
                    _cache.TryRemove(key, out _);
            }
            catch (Exception ex) { AiHostLog.Warn("CleanupCache error: " + ex.Message); }
        }

        private static void TrimHistory(List<ChatMessage> list, int maxMessages, int maxChars)
        {
            maxMessages = Math.Max(0, Math.Min(50, maxMessages));
            maxChars = Math.Max(0, maxChars);
            if (maxMessages == 0 || maxChars == 0) { list.Clear(); return; }

            if (list.Count > maxMessages)
                list.RemoveRange(0, list.Count - maxMessages);

            int total = 0;
            for (int i = list.Count - 1; i >= 0; i--)
            {
                total += (list[i].Content ?? "").Length;
                if (total > maxChars)
                {
                    list.RemoveRange(0, i);
                    break;
                }
            }
        }

        private static string GetCallerKey()
        {
            try
            {
                var caller = XlCall.Excel(XlCall.xlfCaller) as ExcelReference;
                if (caller == null) return "";
                return $"{caller.SheetId}:{caller.RowFirst}:{caller.ColumnFirst}";
            }
            catch (Exception ex) { AiHostLog.Warn("GetCallerKey error: " + ex.Message); return ""; }
        }

        private static string BuildContextTsv(object range, int maxRows, int maxCols, int maxChars, out bool truncated)
        {
            truncated = false;
            if (range == null || range is ExcelMissing) return "";

            object[,] arr = range as object[,];
            if (arr == null)
            {
                string one = ToText(range);
                if (string.IsNullOrWhiteSpace(one)) return "";
                arr = new object[1, 1];
                arr[0, 0] = one;
            }

            int rows = arr.GetLength(0);
            int cols = arr.GetLength(1);
            rows = Math.Min(rows, Math.Max(1, maxRows));
            cols = Math.Min(cols, Math.Max(1, maxCols));

            var sb = new StringBuilder();
            for (int r = 0; r < rows; r++)
            {
                if (r > 0) sb.Append('\n');
                for (int c = 0; c < cols; c++)
                {
                    if (c > 0) sb.Append('\t');
                    string cell = ToText(arr[r, c]);
                    cell = cell.Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ');
                    sb.Append(cell);
                }
                if (sb.Length > maxChars)
                {
                    sb.Length = maxChars;
                    truncated = true;
                    break;
                }
            }
            if (rows < arr.GetLength(0) || cols < arr.GetLength(1)) truncated = true;
            return sb.ToString();
        }

        private static string BuildCacheKey(AiSettings s, string templateId, string userText)
        {
            using var sha = SHA256.Create();
            string raw = $"{s.BaseUrl}|{s.Model}|{templateId}|{userText}";
            var bytes = sha.ComputeHash(Encoding.UTF8.GetBytes(raw));
            return Convert.ToBase64String(bytes);
        }

        private static string ToText(object v)
        {
            if (v == null) return "";
            if (v is ExcelMissing) return "missing";
            if (v is ExcelEmpty) return "";
            if (v is double d) return d.ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (v is bool b) return b ? "true" : "false";
            return v.ToString() ?? "";
        }
    }
}
