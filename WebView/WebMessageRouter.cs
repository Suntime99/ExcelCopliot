using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using ExcelCopilotAI;
using ExcelCopilotAI.AI;
using ExcelCopilotAI.ExcelIntegration;
using Newtonsoft.Json;

namespace ExcelCopilotAI.WebView
{
    /// <summary>
    /// 消息路由器：接收 JS 端消息，根据 type 分发到对应处理方法
    /// </summary>
    public sealed class WebMessageRouter
    {
        /// <summary>调试日志开关：发布时设为 false</summary>
        private const bool DebugLog = true;
        private readonly Action<object> _sendToJs;
        private CancellationTokenSource _currentAiCts;
        private readonly object _aiLock = new object();

        public WebMessageRouter(Action<object> sendToJs)
        {
            _sendToJs = sendToJs;
        }

        public void HandleFromJs(string json)
        {
            if (string.IsNullOrWhiteSpace(json)) return;

            try
            {
                var dict = JsonCompat.DeserializeDict(json);
                string msgType = JsonCompat.GetString(dict, "type");
                string requestId = JsonCompat.GetString(dict, "requestId");

                AiHostLog.Info("<=JS Type=" + msgType);

                switch (msgType)
                {
                    case nameof(WebMessageProtocol.JsToHostType.UI_READY):
                        HandleUiReady(requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.LOAD_SETTINGS):
                        HandleLoadSettings(requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.SAVE_SETTINGS):
                        HandleSaveSettings(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.TEST_LLM_REGISTRATION):
                        HandleTestLlmRegistration(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.OPEN_INDEPENDENT_WINDOW):
                        HandleOpenIndependentWindow(requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.GET_SELECTION_CONTEXT):
                        HandleGetSelectionContext(requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.AI_RUN):
                        HandleAiRun(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.CANCEL):
                        HandleCancel(requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.CLEAR_HISTORY):
                        HandleClearHistory(requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.WRITE_REPORT_SHEET):
                        HandleWriteReportSheet(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.WRITE_TABLE_SHEET):
                        HandleWriteTableSheet(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.WRITE_BACK_CELL):
                        HandleWriteBackCell(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.CHART_PREVIEW):
                        HandleChartPreview(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.CHART_PREVIEW_FROM_SHEET):
                        HandleChartPreviewFromSheet(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.APPLY_CHART_PREVIEW):
                        HandleApplyChartPreview(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.CANCEL_CHART_PREVIEW):
                        HandleCancelChartPreview(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.STYLE_PREVIEW):
                        HandleStylePreview(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.APPLY_STYLE_PREVIEW):
                        HandleApplyStylePreview(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.CANCEL_STYLE_PREVIEW):
                        HandleCancelStylePreview(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.UPSERT_LLM_REGISTRATION):
                        HandleUpsertLlmRegistration(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.DELETE_LLM_REGISTRATION):
                        HandleDeleteLlmRegistration(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.SET_ACTIVE_LLM):
                        HandleSetActiveLlm(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.TEST_CONNECTION):
                        HandleTestConnection(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.SAVE_SESSION):
                        HandleSaveSession(dict, requestId);
                        break;
                    case nameof(WebMessageProtocol.JsToHostType.LOAD_SESSION):
                        HandleLoadSession(requestId);
                        break;
                    default:
                        AiHostLog.Warn("Unknown message type: " + msgType);
                        break;
                }
            }
            catch (Exception ex)
            {
                AiHostLog.Error("WebMessageRouter.HandleFromJs error: " + ex.ToString());
            }
        }

        #region 设置相关

        private void HandleUiReady(string requestId)
        {
            HandleLoadSettings(requestId);
        }

        private void HandleLoadSettings(string requestId)
        {
            try
            {
                var settings = AiSettingsService.Load();
                var safeSettings = BuildSafeSettings(settings);
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.SETTINGS_LOADED), requestId, payload = safeSettings });
            }
            catch (Exception ex)
            {
                SendError(requestId, "加载设置失败: " + ex.Message);
            }
        }

        private void HandleSaveSettings(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                var savedSettings = AiSettingsService.SaveFromDict(payloadDict);
                var safeSettings = BuildSafeSettings(savedSettings);
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.SETTINGS_LOADED), requestId, payload = safeSettings });
            }
            catch (Exception ex)
            {
                SendError(requestId, "保存设置失败: " + ex.Message);
            }
        }

        private void HandleTestLlmRegistration(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                if (DebugLog) AiHostLog.Info("[DEBUG-TEST] 1. 原始 payloadDict keys: " + string.Join(",", payloadDict.Keys));
                if (payloadDict.ContainsKey("apiKey"))
                    if (DebugLog) AiHostLog.Info("[DEBUG-TEST] 2. payloadDict[apiKey] 长度=" + (payloadDict["apiKey"]?.ToString()?.Length ?? -1));
                else
                    if (DebugLog) AiHostLog.Info("[DEBUG-TEST] 2. payloadDict 中无 apiKey 键");

                var jObj = Newtonsoft.Json.Linq.JObject.FromObject(payloadDict);
                if (DebugLog) AiHostLog.Info("[DEBUG-TEST] 3. JObject keys: " + string.Join(",", jObj.Properties().Select(p => p.Name)));
                if (jObj.ContainsKey("apiKey"))
                    if (DebugLog) AiHostLog.Info("[DEBUG-TEST] 4. JObject[apiKey] 值长度=" + (jObj["apiKey"]?.ToString()?.Length ?? -1));

                var registration = jObj.ToObject<LlmRegistration>();
                if (DebugLog) AiHostLog.Info("[DEBUG-TEST] 5. ToObject<LlmRegistration> 完成, ApiKey长度=" + (registration?.ApiKey?.Length ?? -1)
                    + ", BaseUrl=" + (registration?.BaseUrl ?? "null")
                    + ", Model=" + (registration?.Model ?? "null"));

                AiSettingsService.TestConnectionAsync(registration, result =>
                {
                    if (DebugLog) AiHostLog.Info("[DEBUG-TEST] 6. TestConnectionAsync 回调触发");
                    SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.TEST_RESULT), requestId, payload = result });
                    AiHostLog.Flush();
                });
            }
            catch (Exception ex)
            {
                if (DebugLog) AiHostLog.Error("[DEBUG-TEST] EXCEPTION: " + ex.ToString());
                AiHostLog.Flush();
                SendError(requestId, "测试LLM连接失败: " + ex.Message);
            }
        }

        private void HandleUpsertLlmRegistration(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                if (DebugLog) AiHostLog.Info("[DEBUG-UPSERT] 1. 原始 payloadDict keys: " + string.Join(",", payloadDict.Keys));
                if (payloadDict.ContainsKey("apiKey"))
                    if (DebugLog) AiHostLog.Info("[DEBUG-UPSERT] 2. payloadDict[apiKey] 长度=" + (payloadDict["apiKey"]?.ToString()?.Length ?? -1));
                else
                    if (DebugLog) AiHostLog.Info("[DEBUG-UPSERT] 2. payloadDict 中无 apiKey 键");

                var jObj = Newtonsoft.Json.Linq.JObject.FromObject(payloadDict);
                if (DebugLog) AiHostLog.Info("[DEBUG-UPSERT] 3. JObject keys: " + string.Join(",", jObj.Properties().Select(p => p.Name)));

                var registration = jObj.ToObject<LlmRegistration>();
                if (DebugLog) AiHostLog.Info("[DEBUG-UPSERT] 4. ToObject 完成, ApiKey长度=" + (registration?.ApiKey?.Length ?? -1)
                    + ", ApiKeyEncrypted长度=" + (registration?.ApiKeyEncrypted?.Length ?? -1)
                    + ", BaseUrl=" + (registration?.BaseUrl ?? "null")
                    + ", Model=" + (registration?.Model ?? "null")
                    + ", Alias=" + (registration?.Alias ?? "null")
                    + ", Id=" + (registration?.Id ?? "null"));

                if (registration == null) { SendError(requestId, "无效的注册信息"); return; }

                // 如果用户输入了新的 ApiKey，加密后存储到 ApiKeyEncrypted
                if (!string.IsNullOrWhiteSpace(registration.ApiKey))
                {
                    registration.ApiKeyEncrypted = AiSettingsService.EncryptApiKey(registration.ApiKey);
                    if (DebugLog) AiHostLog.Info("[DEBUG-UPSERT] 5. ApiKey 已加密, ApiKeyEncrypted长度=" + (registration.ApiKeyEncrypted?.Length ?? -1));
                }
                else
                {
                    if (DebugLog) AiHostLog.Info("[DEBUG-UPSERT] 5. ApiKey 为空，跳过加密");
                }

                var settings = AiSettingsService.Load();
                if (DebugLog) AiHostLog.Info("[DEBUG-UPSERT] 6. Load settings 完成, 现有 Registrations 数量=" + (settings.Registrations?.Count ?? 0));

                var existing = settings.Registrations?.FindIndex(r => r.Id == registration.Id);
                if (DebugLog) AiHostLog.Info("[DEBUG-UPSERT] 7. existing index=" + existing + " (>=0 表示更新, <0 表示新增)");

                if (existing >= 0)
                {
                    registration.UpdatedAt = DateTimeOffset.Now.ToUnixTimeMilliseconds();
                    settings.Registrations[existing.Value] = registration;
                    if (DebugLog) AiHostLog.Info("[DEBUG-UPSERT] 8a. 更新已有注册项");
                }
                else
                {
                    registration.CreatedAt = DateTimeOffset.Now.ToUnixTimeMilliseconds();
                    settings.Registrations.Add(registration);
                    if (DebugLog) AiHostLog.Info("[DEBUG-UPSERT] 8b. 新增注册项, 添加后数量=" + settings.Registrations.Count);
                }

                AiSettingsService.Save(settings);
                if (DebugLog) AiHostLog.Info("[DEBUG-UPSERT] 9. Save 完成");
                var safeSettings = BuildSafeSettings(settings);
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.SETTINGS_LOADED), requestId, payload = safeSettings });
                if (DebugLog) AiHostLog.Info("[DEBUG-UPSERT] 10. SETTINGS_LOADED 已发送到 JS");
                AiHostLog.Flush();
            }
            catch (Exception ex)
            {
                if (DebugLog) AiHostLog.Error("[DEBUG-UPSERT] EXCEPTION: " + ex.ToString());
                AiHostLog.Flush();
                SendError(requestId, "保存注册信息失败: " + ex.Message);
            }
        }

        private void HandleDeleteLlmRegistration(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                string id = JsonCompat.GetString(payloadDict, "id");
                if (string.IsNullOrWhiteSpace(id)) { SendError(requestId, "缺少注册项 ID"); return; }

                var settings = AiSettingsService.Load();
                settings.Registrations?.RemoveAll(r => r.Id == id);
                if (settings.ActiveRegistrationId == id) settings.ActiveRegistrationId = "";
                AiSettingsService.Save(settings);
                var safeSettings = BuildSafeSettings(settings);
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.SETTINGS_LOADED), requestId, payload = safeSettings });
            }
            catch (Exception ex)
            {
                SendError(requestId, "删除注册信息失败: " + ex.Message);
            }
        }

        private void HandleSetActiveLlm(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                string id = JsonCompat.GetString(payloadDict, "registrationId")
                    ?? JsonCompat.GetString(payloadDict, "id"); // 兼容两种字段名
                if (DebugLog) AiHostLog.Info("[DEBUG-SET_ACTIVE] 1. 收到 registrationId/id=" + (id ?? "null"));

                var settings = AiSettingsService.Load();
                settings.ActiveRegistrationId = id;
                if (DebugLog) AiHostLog.Info("[DEBUG-SET_ACTIVE] 2. 设置 ActiveRegistrationId=" + (settings.ActiveRegistrationId ?? "null"));

                // 激活注册项：将其配置应用到当前设置
                var reg = settings.Registrations?.Find(r => r.Id == id);
                if (reg != null)
                {
                    settings.BaseUrl = reg.BaseUrl;
                    settings.Model = reg.Model;
                    settings.ApiKey = string.IsNullOrWhiteSpace(reg.ApiKeyEncrypted)
                        ? reg.ApiKey
                        : AiSettingsService.DecryptApiKey(reg.ApiKeyEncrypted);
                    settings.StreamDefault = reg.StreamDefault;
                    if (DebugLog) AiHostLog.Info("[DEBUG-SET_ACTIVE] 3. 找到注册项, BaseUrl=" + (reg.BaseUrl ?? "null") + ", Model=" + (reg.Model ?? "null") + ", ApiKey长度=" + (settings.ApiKey?.Length ?? -1));
                }
                else
                {
                    if (DebugLog) AiHostLog.Info("[DEBUG-SET_ACTIVE] 3. 未找到注册项 id=" + (id ?? "null"));
                }
                AiSettingsService.Save(settings);
                if (DebugLog) AiHostLog.Info("[DEBUG-SET_ACTIVE] 4. Save 完成");
                var safeSettings = BuildSafeSettings(settings);
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.SETTINGS_LOADED), requestId, payload = safeSettings });
            }
            catch (Exception ex)
            {
                SendError(requestId, "激活注册项失败: " + ex.Message);
            }
        }

        private void HandleTestConnection(Dictionary<string, object> dict, string requestId)
        {
            HandleTestLlmRegistration(dict, requestId);
        }

        #endregion

        #region AI 对话

        private void HandleAiRun(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                string userText = JsonCompat.GetString(payloadDict, "userText");
                string templateId = JsonCompat.GetString(payloadDict, "templateId", "chat_general");
                bool stream = true;
                if (payloadDict.TryGetValue("stream", out var streamVal))
                {
                    if (streamVal is bool b) stream = b;
                }

                if (string.IsNullOrWhiteSpace(userText))
                {
                    SendError(requestId, "用户输入不能为空");
                    return;
                }

                var settings = AiSettingsService.Load();
                if (DebugLog)
                {
                    AiHostLog.Info("[DEBUG-AI_RUN] 1. Load 完成");
                    AiHostLog.Info("[DEBUG-AI_RUN]   顶层 BaseUrl=" + (settings.BaseUrl ?? "null") + ", Model=" + (settings.Model ?? "null") + ", ApiKey长度=" + (settings.ApiKey?.Length ?? -1));
                    AiHostLog.Info("[DEBUG-AI_RUN]   ActiveRegistrationId=" + (settings.ActiveRegistrationId ?? "null"));
                    AiHostLog.Info("[DEBUG-AI_RUN]   Registrations数量=" + (settings.Registrations?.Count ?? 0));
                    if (settings.Registrations != null)
                    {
                        for (int i = 0; i < settings.Registrations.Count; i++)
                        {
                            var r = settings.Registrations[i];
                            AiHostLog.Info("[DEBUG-AI_RUN]     [" + i + "] Id=" + (r.Id ?? "null")
                                + ", Alias=" + (r.Alias ?? "null")
                                + ", BaseUrl=" + (r.BaseUrl ?? "null")
                                + ", Model=" + (r.Model ?? "null")
                                + ", ApiKey长度=" + (r.ApiKey?.Length ?? -1)
                                + ", ApiKeyEncrypted长度=" + (r.ApiKeyEncrypted?.Length ?? -1));
                        }
                    }
                }

                string cfgErr = settings.ValidateForRun();
                if (!string.IsNullOrWhiteSpace(cfgErr))
                {
                    if (DebugLog) AiHostLog.Info("[DEBUG-AI_RUN] 2. ValidateForRun 失败: " + cfgErr);
                    SendError(requestId, "配置错误: " + cfgErr);
                    return;
                }

                // 使用合并后的有效配置（顶层字段 + 活动注册项）
                var effectiveSettings = settings.GetEffectiveSettings();
                if (DebugLog)
                {
                    AiHostLog.Info("[DEBUG-AI_RUN] 3. GetEffectiveSettings 完成");
                    AiHostLog.Info("[DEBUG-AI_RUN]   effective BaseUrl=" + (effectiveSettings.BaseUrl ?? "null")
                        + ", Model=" + (effectiveSettings.Model ?? "null")
                        + ", ApiKey长度=" + (effectiveSettings.ApiKey?.Length ?? -1));
                }

                // 取消之前的请求
                lock (_aiLock)
                {
                    _currentAiCts?.Cancel();
                    _currentAiCts?.Dispose();
                    _currentAiCts = new CancellationTokenSource();
                }
                var cts = _currentAiCts;

                var provider = new OpenAICompatibleProvider();

                _ = provider.RunAsync(
                    effectiveSettings,
                    userText,
                    stream: stream,
                    onDelta: delta =>
                    {
                        if (cts.IsCancellationRequested) return;
                        SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.AI_STREAM_DELTA), requestId, payload = new { delta } });
                    },
                    onDone: fullText =>
                    {
                        if (cts.IsCancellationRequested) return;
                        SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.AI_DONE), requestId, payload = new { text = fullText } });
                    },
                    onError: errMsg =>
                    {
                        SendError(requestId, errMsg);
                    },
                    ct: cts.Token,
                    systemPrompt: AiSettingsService.ResolveSystemPrompt(settings, templateId),
                    requestId: requestId);
            }
            catch (Exception ex)
            {
                SendError(requestId, "AI 运行失败: " + ex.Message);
            }
        }

        private void HandleCancel(string requestId)
        {
            try
            {
                lock (_aiLock)
                {
                    _currentAiCts?.Cancel();
                }
                OpenAICompatibleProvider.CancelRequest(requestId);
                AiHostLog.Info("AI request cancelled: " + requestId);
            }
            catch (Exception ex)
            {
                AiHostLog.Warn("Cancel error: " + ex.Message);
            }
        }

        private void HandleClearHistory(string requestId)
        {
            try
            {
                // 清除会话存储中的历史
                SessionStoreService.Save(new List<SessionStoreService.ChatSessionDto>());
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.HISTORY_CLEARED), requestId });
            }
            catch (Exception ex)
            {
                SendError(requestId, "清除历史失败: " + ex.Message);
            }
        }

        #endregion

        #region Excel 操作

        private void HandleGetSelectionContext(string requestId)
        {
            try
            {
                var context = SelectionContextService.GetSelectionContext();
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.SELECTION_CONTEXT), requestId, payload = context });
            }
            catch (Exception ex)
            {
                SendError(requestId, "获取选区上下文失败: " + ex.Message);
            }
        }

        private void HandleWriteReportSheet(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                string title = JsonCompat.GetString(payloadDict, "title", "AI 报告");
                string content = JsonCompat.GetString(payloadDict, "content");

                string sheetName = AiReportWriter.WriteNewWorksheet(title, content);
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.REPORT_WRITTEN), requestId, payload = new { sheetName } });
            }
            catch (Exception ex)
            {
                SendError(requestId, "写入报告失败: " + ex.Message);
            }
        }

        private void HandleWriteTableSheet(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                string title = JsonCompat.GetString(payloadDict, "title");
                string sheetName = JsonCompat.GetString(payloadDict, "sheetName");

                var headersObj = payloadDict.TryGetValue("headers", out var h) ? h : null;
                var rowsObj = payloadDict.TryGetValue("rows", out var r) ? r : null;

                var headers = new List<string>();
                if (headersObj is Newtonsoft.Json.Linq.JArray hArr)
                    foreach (var item in hArr) headers.Add(item?.ToString() ?? "");

                IList<IList<object>> rows = new List<IList<object>>();
                if (rowsObj is Newtonsoft.Json.Linq.JArray rArr)
                    foreach (var rowItem in rArr)
                    {
                        var row = new List<object>();
                        if (rowItem is Newtonsoft.Json.Linq.JArray rowArr)
                            foreach (var cell in rowArr) row.Add(cell?.ToObject<object>() ?? "");
                        rows.Add(row);
                    }

                IList<string> numberFormats = null;
                if (payloadDict.TryGetValue("numberFormats", out var nfObj) && nfObj is Newtonsoft.Json.Linq.JArray nfArr)
                {
                    var nfList = new List<string>();
                    foreach (var item in nfArr) nfList.Add(item?.ToString());
                    numberFormats = nfList;
                }

                bool autoFilter = true;
                if (payloadDict.TryGetValue("autoFilter", out var afVal) && afVal is bool af) autoFilter = af;

                string resultName = TableWriterService.WriteNewWorksheet(title, sheetName, headers, rows, numberFormats, autoFilter);
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.TABLE_WRITTEN), requestId, payload = new { sheetName = resultName } });
            }
            catch (Exception ex)
            {
                SendError(requestId, "写入表格失败: " + ex.Message);
            }
        }

        private void HandleWriteBackCell(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                string content = JsonCompat.GetString(payloadDict, "content");
                string mode = JsonCompat.GetString(payloadDict, "mode", "text");

                ExcelThreadInvoker.Run(() =>
                {
                    var app = ExcelObjectManager.GetExcelApplication();
                    if (app == null) throw new Exception("无法获取 Excel 应用实例");

                    var sel = app.Selection as Microsoft.Office.Interop.Excel.Range;
                    if (sel == null) throw new Exception("请先选择目标单元格");

                    if (mode == "formula" && !content.StartsWith("="))
                        content = "=" + content;

                    // 防止公式注入：text 模式下，对以 = + - @ \t \r 开头的内容添加单引号前缀
                    if (mode != "formula" && content.Length > 0 && "=+-@\t\r".IndexOf(content[0]) >= 0)
                    {
                        content = "'" + content;
                    }
                    sel.Value2 = content;
                }, tag: "WebMessageRouter.HandleWriteBackCell");

                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.WRITE_BACK_DONE), requestId, payload = new { content, mode } });
            }
            catch (Exception ex)
            {
                SendError(requestId, "写回单元格失败: " + ex.Message);
            }
        }

        #endregion

        #region 图表操作

        private void HandleChartPreview(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                string chartType = JsonCompat.GetString(payloadDict, "chartType", "line");
                string title = JsonCompat.GetString(payloadDict, "title");

                var result = ChartPreviewService.CreatePreviewFromSelection(chartType, title);
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.CHART_PREVIEW_RESULT), requestId, payload = new { sheetName = result.sheetName, chartType = result.chartType } });
            }
            catch (Exception ex)
            {
                SendError(requestId, "创建图表预览失败: " + ex.Message);
            }
        }

        private void HandleChartPreviewFromSheet(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                string sourceSheetName = JsonCompat.GetString(payloadDict, "sourceSheetName");
                string chartType = JsonCompat.GetString(payloadDict, "chartType", "line");
                string title = JsonCompat.GetString(payloadDict, "title");

                var result = ChartPreviewFromSheetService.CreatePreviewFromSheet(sourceSheetName, chartType, title);
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.CHART_PREVIEW_RESULT), requestId, payload = new { sheetName = result.sheetName, chartType = result.chartType } });
            }
            catch (Exception ex)
            {
                SendError(requestId, "从工作表创建图表预览失败: " + ex.Message);
            }
        }

        private void HandleApplyChartPreview(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                string previewSheetName = JsonCompat.GetString(payloadDict, "previewSheetName");

                string finalName = ChartPreviewService.ChartApplyPreview(previewSheetName);
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.CHART_CREATED), requestId, payload = new { sheetName = finalName } });
            }
            catch (Exception ex)
            {
                SendError(requestId, "应用图表预览失败: " + ex.Message);
            }
        }

        private void HandleCancelChartPreview(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                string previewSheetName = JsonCompat.GetString(payloadDict, "previewSheetName");

                ChartPreviewService.ChartCancelPreview(previewSheetName);
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.CHART_PREVIEW_CANCELLED), requestId });
            }
            catch (Exception ex)
            {
                SendError(requestId, "取消图表预览失败: " + ex.Message);
            }
        }

        #endregion

        #region 样式操作

        private void HandleStylePreview(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                string title = JsonCompat.GetString(payloadDict, "title", "");

                string sheetName = StylePreviewService.CreatePreviewFromSelection(title);
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.STYLE_PREVIEW_RESULT), requestId, payload = new { sheetName } });
            }
            catch (Exception ex)
            {
                SendError(requestId, "创建样式预览失败: " + ex.Message);
            }
        }

        private void HandleApplyStylePreview(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                string previewSheetName = JsonCompat.GetString(payloadDict, "previewSheetName");

                string finalName = StylePreviewService.StyleApplyPreview(previewSheetName);
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.STYLE_APPLIED), requestId, payload = new { sheetName = finalName } });
            }
            catch (Exception ex)
            {
                SendError(requestId, "应用样式预览失败: " + ex.Message);
            }
        }

        private void HandleCancelStylePreview(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                var payloadDict = JsonCompat.GetPayloadDict(dict);
                string previewSheetName = JsonCompat.GetString(payloadDict, "previewSheetName");

                StylePreviewService.StyleCancelPreview(previewSheetName);
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.STYLE_PREVIEW_CANCELLED), requestId });
            }
            catch (Exception ex)
            {
                SendError(requestId, "取消样式预览失败: " + ex.Message);
            }
        }

        #endregion

        #region 窗口管理

        private void HandleOpenIndependentWindow(string requestId)
        {
            try
            {
                AiPaneManager.OpenIndependentWindow();
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.OPEN_INDEPENDENT_WINDOW_DONE), requestId });
            }
            catch (Exception ex)
            {
                SendError(requestId, "打开独立窗口失败: " + ex.Message);
            }
        }

        #endregion

        #region 工具方法

        /// <summary>
        /// 构建安全的 registration 列表（遮蔽 apiKey 和 apiKeyEncrypted）
        /// </summary>
        private static object[] BuildSafeRegistrations(List<LlmRegistration> registrations)
        {
            if (registrations == null) return new object[0];
            var safe = new List<object>(registrations.Count);
            foreach (var r in registrations)
            {
                safe.Add(new {
                    id = r.Id,
                    alias = r.Alias,
                    vendor = r.ProviderName,
                    baseUrl = r.BaseUrl,
                    model = r.Model,
                    apiKeyConfigured = r.ApiKeyConfigured,
                    isOpenAiCompatible = r.IsOpenAiCompatible,
                    streamDefault = r.StreamDefault,
                    icon = r.Icon,
                    notes = r.Notes,
                    createdAt = r.CreatedAt,
                    updatedAt = r.UpdatedAt
                });
            }
            return safe.ToArray();
        }

        /// <summary>
        /// 构建安全的 settings 对象（遮蔽 ApiKey 和 ApiKeyEncrypted）
        /// </summary>
        private object BuildSafeSettings(AiSettings settings)
        {
            return new {
                baseUrl = settings.BaseUrl,
                model = settings.Model,
                apiKeyConfigured = !string.IsNullOrWhiteSpace(settings.ApiKey),
                streamDefault = settings.StreamDefault,
                udfRateLimitMs = settings.UdfRateLimitMs,
                udfCacheTtlSeconds = settings.UdfCacheTtlSeconds,
                udfHistoryEnabled = settings.UdfHistoryEnabled,
                udfHistoryMaxMessages = settings.UdfHistoryMaxMessages,
                udfHistoryMaxChars = settings.UdfHistoryMaxChars,
                udfContextMaxRows = settings.UdfContextMaxRows,
                udfContextMaxCols = settings.UdfContextMaxCols,
                udfContextMaxChars = settings.UdfContextMaxChars,
                registrations = BuildSafeRegistrations(settings.Registrations),
                activeRegistrationId = settings.ActiveRegistrationId
            };
        }

        private void SendToJs(object data)
        {
            _sendToJs(data);
        }

        private void HandleSaveSession(Dictionary<string, object> dict, string requestId)
        {
            try
            {
                List<SessionStoreService.ChatSessionDto> sessions;
                // payload 可能直接是 JArray（JS 端发送数组）
                if (dict.TryGetValue("payload", out var payloadObj) && payloadObj != null)
                {
                    string json = JsonConvert.SerializeObject(payloadObj);
                    sessions = JsonConvert.DeserializeObject<List<SessionStoreService.ChatSessionDto>>(json)
                        ?? new List<SessionStoreService.ChatSessionDto>();
                }
                else
                {
                    sessions = new List<SessionStoreService.ChatSessionDto>();
                }
                SessionStoreService.Save(sessions);
            }
            catch (Exception ex)
            {
                AiHostLog.Error("保存会话失败: " + ex.Message);
                SendError(requestId, "保存会话失败: " + ex.Message);
            }
        }

        private void HandleLoadSession(string requestId)
        {
            try
            {
                var sessions = SessionStoreService.Load();
                SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.SESSION_LOADED), requestId, payload = sessions });
            }
            catch (Exception ex)
            {
                AiHostLog.Error("加载会话失败: " + ex.Message);
                SendError(requestId, "加载会话失败: " + ex.Message);
            }
        }

        private void SendError(string requestId, string message)
        {
            AiHostLog.Error("SendError: " + message);
            SendToJs(new { type = nameof(WebMessageProtocol.HostToJsType.AI_ERROR), requestId, payload = new { message } });
        }

        #endregion
    }
}
