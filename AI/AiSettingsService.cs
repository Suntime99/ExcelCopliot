using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json;
using ExcelCopilotAI.WebView;

namespace ExcelCopilotAI.AI
{
    /// <summary>
    /// AI 设置服务：加载/保存/验证设置，管理 LLM 注册项
    /// </summary>
    public static class AiSettingsService
    {
        /// <summary>调试日志开关：发布时设为 false</summary>
        private const bool DebugLog = true;
        private static readonly TimeSpan TestConnectionTimeout = TimeSpan.FromSeconds(15);
        private static readonly object _lock = new object();
        private static AiSettings _cachedSettings;
        private static DateTime _cacheTime = DateTime.MinValue;
        private static readonly TimeSpan CacheTtl = TimeSpan.FromSeconds(5);

        private static string GetSettingsDir()
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "ExcelCopilotAI");
            Directory.CreateDirectory(dir);
            return dir;
        }

        private static string GetSettingsPath()
        {
            return Path.Combine(GetSettingsDir(), "AiSettings.json");
        }

        /// <summary>
        /// 加载设置（带短期缓存）
        /// </summary>
        public static AiSettings Load()
        {
            lock (_lock)
            {
                if (_cachedSettings != null && (DateTime.UtcNow - _cacheTime) < CacheTtl)
                {
                    if (DebugLog) AiHostLog.Info("[DEBUG-LOAD] 命中缓存, Registrations数量=" + (_cachedSettings.Registrations?.Count ?? 0));
                    return _cachedSettings;
                }

                try
                {
                    string path = GetSettingsPath();
                    if (!File.Exists(path))
                    {
                        if (DebugLog) AiHostLog.Info("[DEBUG-LOAD] 设置文件不存在: " + path);
                        _cachedSettings = new AiSettings();
                        _cacheTime = DateTime.UtcNow;
                        return _cachedSettings;
                    }

                    string json = File.ReadAllText(path, Encoding.UTF8);
                    if (DebugLog) AiHostLog.Info("[DEBUG-LOAD] 文件读取成功, JSON长度=" + json.Length);
                    var settings = JsonConvert.DeserializeObject<AiSettings>(json);
                    if (settings == null)
                        settings = new AiSettings();

                    // 确保集合不为 null
                    settings.Registrations ??= new List<LlmRegistration>();

                    // 从加密存储恢复顶层 ApiKey
                    if (!string.IsNullOrWhiteSpace(settings._apiKeyEncrypted))
                    {
                        settings.ApiKey = DecryptApiKey(settings._apiKeyEncrypted);
                    }

                    // 从加密存储恢复每个注册项的 ApiKey
                    foreach (var reg in settings.Registrations)
                    {
                        if (!string.IsNullOrWhiteSpace(reg.ApiKeyEncrypted))
                        {
                            reg.ApiKey = DecryptApiKey(reg.ApiKeyEncrypted);
                        }
                    }

                    if (DebugLog) AiHostLog.Info("[DEBUG-LOAD] 反序列化完成, Registrations数量=" + settings.Registrations.Count
                        + ", ActiveRegistrationId=" + (settings.ActiveRegistrationId ?? "null"));
                    for (int i = 0; i < settings.Registrations.Count; i++)
                    {
                        var r = settings.Registrations[i];
                        if (DebugLog) AiHostLog.Info("[DEBUG-LOAD]   [" + i + "] Id=" + (r.Id ?? "null")
                            + ", Alias=" + (r.Alias ?? "null")
                            + ", Model=" + (r.Model ?? "null")
                            + ", ApiKey长度=" + (r.ApiKey?.Length ?? -1)
                            + ", ApiKeyEncrypted长度=" + (r.ApiKeyEncrypted?.Length ?? -1)
                            + ", ApiKeyConfigured=" + r.ApiKeyConfigured);
                    }

                    _cachedSettings = settings;
                    _cacheTime = DateTime.UtcNow;
                    return settings;
                }
                catch (Exception ex)
                {
                    if (DebugLog) AiHostLog.Error("[DEBUG-LOAD] 加载设置失败: " + ex.ToString());
                    _cachedSettings = new AiSettings();
                    _cacheTime = DateTime.UtcNow;
                    return _cachedSettings;
                }
            }
        }

        /// <summary>
        /// 保存设置
        /// </summary>
        public static void Save(AiSettings settings)
        {
            if (settings == null) return;
            lock (_lock)
            {
                try
                {
                    settings.Registrations ??= new List<LlmRegistration>();

                    if (DebugLog) AiHostLog.Info("[DEBUG-SAVE] 准备保存, Registrations数量=" + settings.Registrations.Count);
                    for (int i = 0; i < settings.Registrations.Count; i++)
                    {
                        var r = settings.Registrations[i];
                        if (DebugLog) AiHostLog.Info("[DEBUG-SAVE]   [" + i + "] Id=" + (r.Id ?? "null")
                            + ", Alias=" + (r.Alias ?? "null")
                            + ", Model=" + (r.Model ?? "null")
                            + ", ApiKey长度=" + (r.ApiKey?.Length ?? -1)
                            + ", ApiKeyEncrypted长度=" + (r.ApiKeyEncrypted?.Length ?? -1)
                            + ", ApiKeyConfigured=" + r.ApiKeyConfigured);
                    }

                    // 加密 ApiKey 后再写入文件
                    if (!string.IsNullOrWhiteSpace(settings.ApiKey))
                    {
                        settings._apiKeyEncrypted = EncryptApiKey(settings.ApiKey);
                        settings.ApiKey = "";
                        if (DebugLog) AiHostLog.Info("[DEBUG-SAVE] 顶层 ApiKey 已加密并清空");
                    }

                    string json = JsonConvert.SerializeObject(settings, Formatting.Indented);
                    if (DebugLog) AiHostLog.Info("[DEBUG-SAVE] 序列化完成, JSON长度=" + json.Length);

                    // 检查 JSON 中是否包含 Registrations（Newtonsoft.Json 默认保留原始大小写）
                    if (json.Contains("\"Registrations\"") || json.Contains("\"registrations\""))
                        if (DebugLog) AiHostLog.Info("[DEBUG-SAVE] JSON 中包含 Registrations 字段");
                    else
                        if (DebugLog) AiHostLog.Warn("[DEBUG-SAVE] JSON 中不包含 Registrations 字段！");

                    File.WriteAllText(GetSettingsPath(), json, Encoding.UTF8);
                    if (DebugLog) AiHostLog.Info("[DEBUG-SAVE] 文件写入成功: " + GetSettingsPath());
                    _cachedSettings = settings;
                    _cacheTime = DateTime.UtcNow;
                }
                catch (Exception ex)
                {
                    if (DebugLog) AiHostLog.Error("[DEBUG-SAVE] 保存设置失败: " + ex.ToString());
                    throw;
                }
            }
        }

        /// <summary>
        /// 保存设置（从 Dictionary 反序列化后合并到现有设置，保留 Registrations 等不被覆盖）
        /// </summary>
        public static AiSettings SaveFromDict(Dictionary<string, object> payloadDict)
        {
            try
            {
                // 先加载现有完整设置（保留 Registrations、ApiKey 等）
                var settings = Load();

                // 用 JObject 合并 payload 中的字段（只覆盖 payload 中存在的字段）
                var mergeObj = Newtonsoft.Json.Linq.JObject.FromObject(payloadDict);
                var settingsObj = Newtonsoft.Json.Linq.JObject.FromObject(settings);
                foreach (var prop in mergeObj.Properties())
                {
                    // 跳过 registrations 和 _apiKeyEncrypted，防止被空值覆盖
                    if (prop.Name == "Registrations" || prop.Name == "registrations"
                        || prop.Name == "_apiKeyEncrypted") continue;
                    settingsObj[prop.Name] = prop.Value;
                }
                settings = settingsObj.ToObject<AiSettings>();
                if (settings == null) settings = new AiSettings();
                settings.Registrations ??= new List<LlmRegistration>();

                // 从加密存储恢复 ApiKey
                if (!string.IsNullOrWhiteSpace(settings._apiKeyEncrypted))
                {
                    settings.ApiKey = DecryptApiKey(settings._apiKeyEncrypted);
                }

                Save(settings);
                return settings;
            }
            catch (Exception ex)
            {
                AiHostLog.Error("从字典保存设置失败: " + ex.Message);
                return Load();
            }
        }

        /// <summary>
        /// 测试 LLM 连接（异步回调方式，不阻塞 UI 线程）
        /// </summary>
        /// <param name="registration">注册信息</param>
        /// <param name="onResult">结果回调（在后台线程执行）</param>
        public static void TestConnectionAsync(LlmRegistration registration, Action<object> onResult)
        {
            if (registration == null)
            {
                onResult?.Invoke(new { success = false, message = "注册信息不能为空" });
                return;
            }

            string baseUrl = registration.BaseUrl?.TrimEnd('/') ?? "";
            string model = registration.Model ?? "";
            string apiKey = registration.ApiKey ?? "";

            if (string.IsNullOrWhiteSpace(baseUrl))
            {
                onResult?.Invoke(new { success = false, message = "未配置 API 地址" });
                return;
            }
            if (string.IsNullOrWhiteSpace(model))
            {
                onResult?.Invoke(new { success = false, message = "未配置模型名称" });
                return;
            }

            var settings = new AiSettings
            {
                BaseUrl = baseUrl,
                Model = model,
                ApiKey = apiKey,
                StreamDefault = false
            };

            var provider = new OpenAICompatibleProvider();
            using var cts = new CancellationTokenSource(TestConnectionTimeout);

            _ = SafeRunAsync(provider, settings, cts, onResult);

            // 超时兜底
            _ = System.Threading.Tasks.Task.Delay(TestConnectionTimeout).ContinueWith(_ =>
            {
                if (cts.IsCancellationRequested) return;
                cts.Cancel();
                onResult?.Invoke(new { success = false, message = "连接超时（" + (int)TestConnectionTimeout.TotalSeconds + "秒）" });
            });
        }

        /// <summary>
        /// 安全执行测试连接（防止 fire-and-forget 吞掉异常）
        /// </summary>
        private static async System.Threading.Tasks.Task SafeRunAsync(
            OpenAICompatibleProvider provider, AiSettings settings,
            CancellationTokenSource cts, Action<object> onResult)
        {
            try
            {
                await provider.RunAsync(
                    settings,
                    "Hi, respond with just 'OK'.",
                    stream: false,
                    onDelta: _ => { },
                    onDone: result =>
                    {
                        string reply = result ?? "";
                        onResult?.Invoke(new { success = true, message = "连接成功", reply = reply.Length > 100 ? reply.Substring(0, 100) + "..." : reply });
                    },
                    onError: err =>
                    {
                        onResult?.Invoke(new { success = false, message = "连接失败: " + err });
                    },
                    ct: cts.Token);
            }
            catch (System.OperationCanceledException)
            {
                // 超时取消，由超时兜底逻辑处理
            }
            catch (Exception ex)
            {
                AiHostLog.Warn("TestConnection RunAsync exception: " + ex.Message);
                onResult?.Invoke(new { success = false, message = "连接异常: " + ex.Message });
            }
        }

        /// <summary>
        /// 根据模板 ID 解析系统提示词
        /// </summary>
        public static string ResolveSystemPrompt(AiSettings settings, string templateId)
        {
            if (settings == null || string.IsNullOrWhiteSpace(templateId))
                return GetDefaultSystemPrompt();

            return templateId switch
            {
                "chat_general" => GetDefaultSystemPrompt(),
                "selection_analyze" => "你是一个 Excel 数据分析助手。用户会提供选区数据（TSV 格式），请分析数据特征、趋势和异常值，给出专业见解。",
                "writeback_text" => "你是一个 Excel 写回助手。用户要求你生成纯文本内容写入 Excel 单元格。请只输出要写入的文本，不要包含任何解释或格式标记。",
                "writeback_formula" => "你是一个 Excel 公式助手。用户要求你生成 Excel 公式。请只输出公式（以 = 开头），不要包含任何解释。",
                "writeback_json" => "你是一个 Excel 写回助手。请以 JSON 格式输出操作指令：{\"mode\":\"text\",\"content\":\"要写入的内容\"}。mode 可选 text/formula。",
                "formula_json" => "你是一个 Excel 公式助手。请以 JSON 格式输出公式：{\"mode\":\"formula\",\"content\":\"=公式内容\"}。",
                "table_json" => "你是一个 Excel 建表助手。请以 JSON 格式输出表格数据：{\"title\":\"标题\",\"sheetName\":\"工作表名\",\"headers\":[\"列1\",\"列2\"],\"rows\":[[\"值1\",\"值2\"]]}。可选字段：numberFormats（字符串数组）、autoFilter（布尔值）。",
                "plan_json" => "你是一个 Excel 操作编排助手。请以 JSON 格式输出操作计划：{\"actions\":[{\"type\":\"write_table\",\"params\":{...}}]}。支持的 action type：write_table、write_back、style_from_selection、chart_from_selection、chart_from_last_table。",
                _ => GetDefaultSystemPrompt()
            };
        }

        private static string GetDefaultSystemPrompt()
        {
            return "你是 Excel Copilot 助手，可以帮助用户分析数据、生成公式、创建图表和美化表格。" +
                   "请用简洁专业的中文回答问题。" +
                   "当需要操作 Excel 时，请使用结构化 JSON 格式输出指令。";
        }

        /// <summary>
        /// 使用 DPAPI 加密 API Key
        /// </summary>
        public static string EncryptApiKey(string plainText)
        {
            if (string.IsNullOrWhiteSpace(plainText)) return "";
            try
            {
                byte[] plain = Encoding.UTF8.GetBytes(plainText);
                byte[] encrypted = ProtectedData.Protect(plain, null, DataProtectionScope.CurrentUser);
                return Convert.ToBase64String(encrypted);
            }
            catch (Exception ex)
            {
                AiHostLog.Warn("EncryptApiKey failed: " + ex.Message);
                return "";
            }
        }

        /// <summary>
        /// 使用 DPAPI 解密 API Key
        /// </summary>
        public static string DecryptApiKey(string encryptedText)
        {
            if (string.IsNullOrWhiteSpace(encryptedText)) return "";
            try
            {
                byte[] encrypted = Convert.FromBase64String(encryptedText);
                byte[] plain = ProtectedData.Unprotect(encrypted, null, DataProtectionScope.CurrentUser);
                return Encoding.UTF8.GetString(plain);
            }
            catch (Exception ex)
            {
                AiHostLog.Warn("DecryptApiKey failed: " + ex.Message);
                return "";
            }
        }

        /// <summary>
        /// 清除设置缓存（下次 Load 时重新读取文件）
        /// </summary>
        public static void InvalidateCache()
        {
            lock (_lock)
            {
                _cachedSettings = null;
                _cacheTime = DateTime.MinValue;
            }
        }
    }
}
