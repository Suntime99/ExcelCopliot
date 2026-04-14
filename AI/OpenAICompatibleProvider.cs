using System;
using System.Collections.Generic;
using System.IO;
using System.Net.Http;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace ExcelCopilotAI.AI
{
    /// <summary>
    /// OpenAI 兼容 API 调用提供者
    /// 支持流式（SSE）和非流式两种模式
    /// </summary>
    public class OpenAICompatibleProvider
    {
        private static readonly TimeSpan DefaultTimeout = TimeSpan.FromSeconds(120);
        private const string UserAgent = "ExcelCopilotAI/1.0";
        private static readonly HttpClient _http = new HttpClient();
        private static readonly HashSet<string> _cancelledRequests = new HashSet<string>();
        private static readonly Timer _cleanupTimer;

        static OpenAICompatibleProvider()
        {
            _http.Timeout = DefaultTimeout;
            _http.DefaultRequestHeaders.Add("User-Agent", UserAgent);

            // 定期清理已完成的取消请求记录，防止内存泄漏
            _cleanupTimer = new Timer(_ => CleanupCancelledRequests(), null, TimeSpan.FromMinutes(5), TimeSpan.FromMinutes(5));

            // DNS 刷新：每5分钟重建连接，避免长时间运行后 DNS 更新无法生效
            System.Net.ServicePointManager.FindServicePoint(new System.Uri("https://api.openai.com"))
                .ConnectionLeaseTimeout = (int)TimeSpan.FromMinutes(5).TotalMilliseconds;
        }

        /// <summary>
        /// 取消正在进行的请求
        /// </summary>
        public static void CancelRequest(string requestId)
        {
            if (!string.IsNullOrWhiteSpace(requestId))
            {
                lock (_cancelledRequests)
                {
                    _cancelledRequests.Add(requestId);
                }
            }
        }

        /// <summary>
        /// 定期清理过期的取消请求记录（超过 5 分钟的）
        /// </summary>
        private static void CleanupCancelledRequests()
        {
            lock (_cancelledRequests)
            {
                // 简单策略：如果积累过多就清空（取消请求是短生命周期的）
                if (_cancelledRequests.Count > 100)
                {
                    _cancelledRequests.Clear();
                }
            }
        }

        /// <summary>
        /// 执行 AI 请求
        /// </summary>
        /// <param name="settings">AI 设置</param>
        /// <param name="userText">用户输入文本</param>
        /// <param name="stream">是否使用流式传输</param>
        /// <param name="onDelta">流式增量回调</param>
        /// <param name="onDone">完成回调（返回完整文本）</param>
        /// <param name="onError">错误回调</param>
        /// <param name="ct">取消令牌</param>
        /// <param name="history">对话历史</param>
        /// <param name="systemPrompt">系统提示词（可选，覆盖默认）</param>
        /// <param name="requestId">请求标识（用于取消）</param>
        public async Task RunAsync(
            AiSettings settings,
            string userText,
            bool stream,
            Action<string> onDelta,
            Action<string> onDone,
            Action<string> onError,
            CancellationToken ct,
            IReadOnlyList<ChatMessage> history = null,
            string systemPrompt = null,
            string requestId = null)
        {
            if (settings == null) { onError?.Invoke("设置不能为空"); return; }
            if (string.IsNullOrWhiteSpace(userText)) { onError?.Invoke("用户输入不能为空"); return; }

            string baseUrl = settings.BaseUrl?.TrimEnd('/') ?? "";
            string model = settings.Model ?? "";
            string apiKey = settings.ApiKey ?? "";

            if (string.IsNullOrWhiteSpace(baseUrl)) { onError?.Invoke("未配置 API 地址"); return; }
            if (string.IsNullOrWhiteSpace(model)) { onError?.Invoke("未配置模型名称"); return; }

            try
            {
                // 构建消息列表
                var messages = new List<JObject>();

                // 系统提示词
                string sysPrompt = systemPrompt ?? AiSettingsService.ResolveSystemPrompt(settings, "chat_general");
                if (!string.IsNullOrWhiteSpace(sysPrompt))
                {
                    messages.Add(new JObject { ["role"] = "system", ["content"] = sysPrompt });
                }

                // 历史消息
                if (history != null)
                {
                    foreach (var msg in history)
                    {
                        if (msg == null || string.IsNullOrWhiteSpace(msg.Role)) continue;
                        messages.Add(new JObject { ["role"] = msg.Role, ["content"] = msg.Content ?? "" });
                    }
                }

                // 用户消息
                messages.Add(new JObject { ["role"] = "user", ["content"] = userText });

                var requestBody = new JObject
                {
                    ["model"] = model,
                    ["messages"] = JArray.FromObject(messages),
                    ["stream"] = stream
                };

                // 构建请求 URL
                string url = baseUrl;
                if (!url.Contains("/chat/completions"))
                {
                    url = url.TrimEnd('/') + "/chat/completions";
                }

                var request = new HttpRequestMessage(HttpMethod.Post, url);
                request.Content = new StringContent(requestBody.ToString(), Encoding.UTF8, "application/json");

                if (!string.IsNullOrWhiteSpace(apiKey))
                {
                    request.Headers.Add("Authorization", "Bearer " + apiKey);
                }

                if (stream)
                {
                    await HandleStreamResponseAsync(request, requestId, onDelta, onDone, onError, ct);
                }
                else
                {
                    await HandleNonStreamResponseAsync(request, onDone, onError, ct);
                }
            }
            catch (OperationCanceledException)
            {
                onError?.Invoke("请求已取消");
            }
            catch (Exception ex)
            {
                onError?.Invoke($"请求异常: {ex.Message}");
            }
        }

        private async Task HandleNonStreamResponseAsync(
            HttpRequestMessage request,
            Action<string> onDone,
            Action<string> onError,
            CancellationToken ct)
        {
            using var response = await _http.SendAsync(request, ct);
            string body = await response.Content.ReadAsStringAsync();

            if (!response.IsSuccessStatusCode)
            {
                onError?.Invoke($"API 错误 ({(int)response.StatusCode}): {body}");
                return;
            }

            try
            {
                var json = JObject.Parse(body);
                var choices = json["choices"];
                if (choices == null || !choices.HasValues)
                {
                    onError?.Invoke("API 返回空结果");
                    return;
                }
                var content = choices[0]?["message"]?["content"]?.ToString() ?? "";
                onDone?.Invoke(content);
            }
            catch (Exception ex)
            {
                onError?.Invoke($"解析响应失败: {ex.Message}");
            }
        }

        private async Task HandleStreamResponseAsync(
            HttpRequestMessage request,
            string requestId,
            Action<string> onDelta,
            Action<string> onDone,
            Action<string> onError,
            CancellationToken ct)
        {
            using var response = await _http.SendAsync(
                request, HttpCompletionOption.ResponseHeadersRead, ct);

            if (!response.IsSuccessStatusCode)
            {
                string body = await response.Content.ReadAsStringAsync();
                onError?.Invoke($"API 错误 ({(int)response.StatusCode}): {body}");
                return;
            }

            var fullBuilder = new StringBuilder();
            using var stream = await response.Content.ReadAsStreamAsync();
            using var reader = new StreamReader(stream);

            while (!reader.EndOfStream)
            {
                if (ct.IsCancellationRequested) break;

                // 检查是否被取消
                if (!string.IsNullOrWhiteSpace(requestId))
                {
                    lock (_cancelledRequests)
                    {
                        if (_cancelledRequests.Contains(requestId))
                        {
                            _cancelledRequests.Remove(requestId);
                            onError?.Invoke("请求已取消");
                            return;
                        }
                    }
                }

                string line = await reader.ReadLineAsync();
                if (string.IsNullOrWhiteSpace(line)) continue;
                if (!line.StartsWith("data:")) continue;

                string data = line.Substring("data:".Length).Trim();
                if (data == "[DONE]")
                {
                    onDone?.Invoke(fullBuilder.ToString());
                    return;
                }

                try
                {
                    var json = JObject.Parse(data);
                    var delta = json["choices"]?[0]?["delta"]?["content"]?.ToString();
                    if (!string.IsNullOrEmpty(delta))
                    {
                        fullBuilder.Append(delta);
                        onDelta?.Invoke(delta);
                    }
                }
                catch
                {
                    // 忽略无法解析的行
                }
            }

            // 流结束但未收到 [DONE]
            if (fullBuilder.Length > 0)
            {
                onDone?.Invoke(fullBuilder.ToString());
            }
            else
            {
                onError?.Invoke("流式响应异常结束");
            }
        }
    }
}
