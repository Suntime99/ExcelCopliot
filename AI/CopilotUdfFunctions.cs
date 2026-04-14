using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using ExcelDna.Integration;
using ExcelCopilotAI.ExcelIntegration;

namespace ExcelCopilotAI.AI
{
    public static class CopilotUdfFunctions
    {
        [ExcelFunction(Name = "COPILOT", Description = "通过大模型执行自然语言指令（返回文本）。第二参数可选：数据上下文区域）")]
        public static object COPILOT(
            [ExcelArgument(Description = "自然语言指令")] string prompt,
            [ExcelArgument(Description = "可选：上下文区域（Range）")] object context = null,
            [ExcelArgument(Description = "可选：刷新键（任意值；变化会强制重新请求）")] object refresh = null,
            [ExcelArgument(Description = "可选：是否启用单元格多轮上下文 TRUE/FALSE（默认读配置）")] object useHistory = null)
        {
            return CopilotUdfRunner.Run(prompt, context, tableMode: false, refresh: refresh, useHistory: useHistory);
        }

        [ExcelFunction(Name = "COPILOT_TABLE", Description = "通过大模型执行自然语言指令（返回二维表，可溢出）。第二参数：上下文区域（Range）")]
        public static object COPILOT_TABLE(
            [ExcelArgument(Description = "自然语言指令")] string prompt,
            [ExcelArgument(Description = "上下文区域（Range）")] object context,
            [ExcelArgument(Description = "可选：刷新键（任意值；变化会强制重新请求）")] object refresh = null,
            [ExcelArgument(Description = "可选：是否启用单元格多轮上下文 TRUE/FALSE（默认读配置）")] object useHistory = null)
        {
            return CopilotUdfRunner.Run(prompt, context, tableMode: true, refresh: refresh, useHistory: useHistory);
        }
    }

    internal static class CopilotUdfRunner
    {
        private sealed class CacheEntry
        {
            public DateTimeOffset At { get; set; }
            public object Value { get; set; }
            public string Error { get; set; }
        }

        private static readonly ConcurrentDictionary<string, CacheEntry> Cache = new ConcurrentDictionary<string, CacheEntry>();
        private static readonly ConcurrentDictionary<string, DateTimeOffset> LastStart = new ConcurrentDictionary<string, DateTimeOffset>();
        private static readonly ConcurrentDictionary<string, List<AiChatService.ChatHistoryItem>> PerCallerHistory =
            new ConcurrentDictionary<string, List<AiChatService.ChatHistoryItem>>();

        public static object Run(string prompt, object context, bool tableMode, object refresh, object useHistory)
        {
            prompt = (prompt ?? "").Trim();
            if (string.IsNullOrWhiteSpace(prompt))
                return "请输入prompt（例如：\"总结这张表\"）";

            var s = AiSettingsService.Load();
            var cacheTtl = (s.UdfCacheTtlSeconds <= 0) ? TimeSpan.MaxValue : TimeSpan.FromSeconds(s.UdfCacheTtlSeconds);
            var rateLimit = TimeSpan.FromMilliseconds(Math.Max(0, s.UdfRateLimitMs));

            string ctx = BuildContextTsv(context, maxRows: s.UdfContextMaxRows, maxCols: s.UdfContextMaxCols, maxChars: s.UdfContextMaxChars);
            string ctxHash = Sha1Short(ctx);

            string baseUrl = (s.BaseUrl ?? "").Trim();
            string model = (s.Model ?? "").Trim();
            string refreshKey = NormalizeScalar(refresh);

            string callerKey = GetCallerKey();
            bool historyEnabled = ResolveBool(useHistory, s.UdfHistoryEnabled);

            string keyMaterial = $"{(tableMode ? "T" : "S")}|{baseUrl}|{model}|{prompt}|{ctxHash}|{callerKey}|{refreshKey}|H={(historyEnabled ? 1 : 0)}";
            string topicKey = Sha1Short(keyMaterial);

            if (Cache.TryGetValue(topicKey, out var ce) && (DateTimeOffset.Now - ce.At) <= cacheTtl)
            {
                if (!string.IsNullOrWhiteSpace(ce.Error))
                    return $"#ERROR: {ce.Error}";
                return ce.Value ?? "";
            }

            if (LastStart.TryGetValue(topicKey, out var last) && (DateTimeOffset.Now - last) < rateLimit)
            {
                return "处理中";
            }

            return ExcelAsyncUtil.Observe(
                tableMode ? "COPILOT_TABLE" : "COPILOT",
                topicKey,
                () => new CopilotSingleShotObservable(topicKey, prompt, ctx, tableMode, callerKey, historyEnabled, s.UdfHistoryMaxMessages, s.UdfHistoryMaxChars));
        }

        private sealed class CopilotSingleShotObservable : IExcelObservable
        {
            private readonly string _topicKey;
            private readonly string _prompt;
            private readonly string _ctx;
            private readonly bool _tableMode;
            private readonly string _callerKey;
            private readonly bool _historyEnabled;
            private readonly int _historyMaxMessages;
            private readonly int _historyMaxChars;
            private readonly List<IExcelObserver> _observers = new List<IExcelObserver>();
            private bool _started;
            private bool _completed;

            public CopilotSingleShotObservable(string topicKey, string prompt, string ctx, bool tableMode, string callerKey, bool historyEnabled, int historyMaxMessages, int historyMaxChars)
            {
                _topicKey = topicKey;
                _prompt = prompt;
                _ctx = ctx;
                _tableMode = tableMode;
                _callerKey = callerKey ?? "";
                _historyEnabled = historyEnabled;
                _historyMaxMessages = Math.Max(0, historyMaxMessages);
                _historyMaxChars = Math.Max(0, historyMaxChars);
            }

            public IDisposable Subscribe(IExcelObserver observer)
            {
                lock (_observers)
                {
                    _observers.Add(observer);
                }

                var s = AiSettingsService.Load();
                var cacheTtl = (s.UdfCacheTtlSeconds <= 0) ? TimeSpan.MaxValue : TimeSpan.FromSeconds(s.UdfCacheTtlSeconds);
                if (Cache.TryGetValue(_topicKey, out var ce) && (DateTimeOffset.Now - ce.At) <= cacheTtl)
                {
                    if (!string.IsNullOrWhiteSpace(ce.Error))
                        observer.OnNext($"#ERROR: {ce.Error}");
                    else
                        observer.OnNext(ce.Value ?? "");
                    observer.OnCompleted();
                    return new Unsubscriber(_observers, observer);
                }

                observer.OnNext("处理中");

                StartOnce();
                return new Unsubscriber(_observers, observer);
            }

            private void StartOnce()
            {
                lock (_observers)
                {
                    if (_started) return;
                    _started = true;
                }

                LastStart[_topicKey] = DateTimeOffset.Now;

                Task.Run(async () =>
                {
                    try
                    {
                        string requestId = "udf_" + _topicKey;
                        var tcs = new TaskCompletionSource<string>();

                        string userText = _prompt;
                        if (_tableMode)
                        {
                            userText =
                                _prompt +
                                "\n\n【输出要求】\n" +
                                "1) 仅输出一个 Markdown 表格（GFM），不要输出任何额外解释文字。\n" +
                                "2) 第一行必须是表头；如果无法确定表头，请使用通用表头（例如：标签/结果/说明）。\n" +
                                "3) 不要使用代码块 ``` 包裹表格。\n";
                        }

                        AiChatService.ChatHistoryItem[] history = null;
                        if (_historyEnabled && !string.IsNullOrWhiteSpace(_callerKey))
                        {
                            history = BuildCallerHistory(_callerKey, _historyMaxMessages, _historyMaxChars);
                        }

                        await AiChatService.RunAsync(
                            requestId: requestId,
                            templateId: "chat_general",
                            userText: userText,
                            stream: false,
                            onDelta: _ => { },
                            onDone: full => tcs.TrySetResult(full ?? ""),
                            onError: err => tcs.TrySetException(new Exception(err ?? "Unknown error")),
                            selectionContext: _ctx,
                            history: history);

                        string fullText = await tcs.Task;
                        object val = ConvertResult(fullText, _tableMode);

                        Cache[_topicKey] = new CacheEntry { At = DateTimeOffset.Now, Value = val, Error = null };
                        TryAppendCallerHistory(_callerKey, _prompt, fullText);
                        Publish(val);
                    }
                    catch (Exception ex)
                    {
                        Cache[_topicKey] = new CacheEntry { At = DateTimeOffset.Now, Value = null, Error = ex.Message };
                        Publish($"#ERROR: {ex.Message}");
                    }
                });
            }

            private void Publish(object value)
            {
                lock (_observers)
                {
                    if (_completed) return;
                    _completed = true;
                    foreach (var ob in _observers.ToArray())
                    {
                        try { ob.OnNext(value); } catch { }
                        try { ob.OnCompleted(); } catch { }
                    }
                }
            }
        }

        private sealed class Unsubscriber : IDisposable
        {
            private readonly List<IExcelObserver> _list;
            private readonly IExcelObserver _observer;

            public Unsubscriber(List<IExcelObserver> list, IExcelObserver observer)
            {
                _list = list;
                _observer = observer;
            }

            public void Dispose()
            {
                lock (_list)
                {
                    _list.Remove(_observer);
                }
            }
        }

        private static object ConvertResult(string fullText, bool tableMode)
        {
            fullText ??= "";
            if (!tableMode) return fullText;

            if (MarkdownTableParser.TryParse(fullText, out var table1Based))
            {
                return ToZeroBasedArray(table1Based);
            }

            return new object[,] { { fullText } };
        }

        private static object[,] ToZeroBasedArray(object[,] arr)
        {
            if (arr == null) return new object[,] { { "" } };
            int rL = arr.GetLowerBound(0);
            int cL = arr.GetLowerBound(1);
            int rU = arr.GetUpperBound(0);
            int cU = arr.GetUpperBound(1);

            if (rL == 0 && cL == 0) return arr;

            int rows = rU - rL + 1;
            int cols = cU - cL + 1;
            var z = new object[rows, cols];
            for (int r = 0; r < rows; r++)
            for (int c = 0; c < cols; c++)
                z[r, c] = arr[rL + r, cL + c];
            return z;
        }

        private static string BuildContextTsv(object context, int maxRows, int maxCols, int maxChars)
        {
            if (context == null || context is ExcelMissing) return "";

            try
            {
                object v = context;
                if (context is ExcelReference xr)
                    v = XlCall.Excel(XlCall.xlCoerce, xr);

                if (v is object[,] arr)
                {
                    int rL = arr.GetLowerBound(0);
                    int cL = arr.GetLowerBound(1);
                    int rU = arr.GetUpperBound(0);
                    int cU = arr.GetUpperBound(1);

                    int rows = Math.Min(maxRows, rU - rL + 1);
                    int cols = Math.Min(maxCols, cU - cL + 1);

                    var sb = new StringBuilder();
                    for (int r = 0; r < rows; r++)
                    {
                        for (int c = 0; c < cols; c++)
                        {
                            string s = arr[rL + r, cL + c]?.ToString() ?? "";
                            s = s.Replace("\r", " ").Replace("\n", " ").Replace("\t", " ");
                            if (s.Length > 200) s = s.Substring(0, 200) + "...";
                            sb.Append(s);
                            if (c < cols - 1) sb.Append('\t');
                        }
                        sb.AppendLine();
                        if (sb.Length >= maxChars) break;
                    }
                    return sb.Length > maxChars ? sb.ToString().Substring(0, maxChars) : sb.ToString();
                }

                return (v?.ToString() ?? "").Trim();
            }
            catch
            {
                return "";
            }
        }

        private static string Sha1Short(string s)
        {
            s ??= "";
            using var sha = SHA1.Create();
            byte[] bytes = sha.ComputeHash(Encoding.UTF8.GetBytes(s));
            return string.Concat(bytes.Take(12).Select(b => b.ToString("x2")));
        }

        private static string GetCallerKey()
        {
            try
            {
                object caller = XlCall.Excel(XlCall.xlfCaller);
                object refText = XlCall.Excel(XlCall.xlfReftext, caller, true);
                return (refText?.ToString() ?? "").Trim();
            }
            catch
            {
                return "";
            }
        }

        private static string NormalizeScalar(object v)
        {
            if (v == null || v is ExcelMissing) return "";
            try
            {
                if (v is double d) return d.ToString("G17");
                return v.ToString()?.Trim() ?? "";
            }
            catch
            {
                return "";
            }
        }

        private static bool ResolveBool(object v, bool fallback)
        {
            if (v == null || v is ExcelMissing) return fallback;
            try
            {
                if (v is bool b) return b;
                if (v is double d) return d != 0;
                var s = v.ToString()?.Trim().ToLowerInvariant();
                if (s == "true" || s == "1" || s == "yes" || s == "y") return true;
                if (s == "false" || s == "0" || s == "no" || s == "n") return false;
                return fallback;
            }
            catch
            {
                return fallback;
            }
        }

        private static AiChatService.ChatHistoryItem[] BuildCallerHistory(string callerKey, int maxMessages, int maxChars)
        {
            if (maxMessages <= 0 || maxChars <= 0) return null;
            if (!PerCallerHistory.TryGetValue(callerKey, out var list) || list == null || list.Count == 0) return null;
            int chars = 0;
            var picked = new List<AiChatService.ChatHistoryItem>();
            for (int i = list.Count - 1; i >= 0 && picked.Count < maxMessages; i--)
            {
                var it = list[i];
                if (it == null) continue;
                var c = it.Content ?? "";
                if (c.Length > 2000) c = c.Substring(0, 2000) + "...";
                chars += c.Length;
                if (chars > maxChars) break;
                picked.Add(new AiChatService.ChatHistoryItem { Role = it.Role, Content = c });
            }
            picked.Reverse();
            return picked.ToArray();
        }

        private static void TryAppendCallerHistory(string callerKey, string userPrompt, string assistantText)
        {
            if (string.IsNullOrWhiteSpace(callerKey)) return;
            try
            {
                var list = PerCallerHistory.GetOrAdd(callerKey, _ => new List<AiChatService.ChatHistoryItem>());
                lock (list)
                {
                    list.Add(new AiChatService.ChatHistoryItem { Role = "user", Content = (userPrompt ?? "").Trim() });
                    list.Add(new AiChatService.ChatHistoryItem { Role = "assistant", Content = (assistantText ?? "").Trim() });
                    if (list.Count > 50) list.RemoveRange(0, list.Count - 50);
                }
            }
            catch { }
        }
    }
}