using System;
using System.Collections.Generic;

namespace ExcelCopilotAI.AI
{
    /// <summary>
    /// AI 设置数据模型
    /// </summary>
    public class AiSettings
    {
        // LLM 连接配置
        public string BaseUrl { get; set; } = "";
        public string Model { get; set; } = "";
        public string ApiKey { get; set; } = "";

        // 加密存储的 API Key（序列化用，运行时使用 ApiKey 明文）
        [Newtonsoft.Json.JsonProperty("_apiKeyEncrypted")]
        internal string _apiKeyEncrypted { get; set; } = "";

        public bool StreamDefault { get; set; } = true;

        // UDF 相关配置
        public int UdfRateLimitMs { get; set; } = 2000;
        public int UdfCacheTtlSeconds { get; set; } = 300;
        public bool UdfHistoryEnabled { get; set; } = true;
        public int UdfHistoryMaxMessages { get; set; } = 10;
        public int UdfHistoryMaxChars { get; set; } = 12000;
        public int UdfContextMaxRows { get; set; } = 50;
        public int UdfContextMaxCols { get; set; } = 20;
        public int UdfContextMaxChars { get; set; } = 20000;

        // 已注册的 LLM 列表
        public List<LlmRegistration> Registrations { get; set; } = new List<LlmRegistration>();

        // 当前激活的注册项 ID
        public string ActiveRegistrationId { get; set; } = "";

        /// <summary>
        /// 验证设置是否满足运行条件，返回错误信息（空字符串表示通过）
        /// 优先使用顶层字段，为空时从 ActiveRegistration 中取
        /// </summary>
        public string ValidateForRun()
        {
            // 如果顶层字段为空，尝试从活动注册项中获取
            var activeReg = Registrations?.Find(r => r.Id == ActiveRegistrationId);
            string baseUrl = BaseUrl;
            string model = Model;
            string apiKey = ApiKey;

            if (string.IsNullOrWhiteSpace(baseUrl) && activeReg != null)
                baseUrl = activeReg.BaseUrl;
            if (string.IsNullOrWhiteSpace(model) && activeReg != null)
                model = activeReg.Model;
            if (string.IsNullOrWhiteSpace(apiKey) && activeReg != null)
                apiKey = activeReg.ApiKey;

            if (string.IsNullOrWhiteSpace(baseUrl))
                return "未配置 API 地址（BaseUrl）";
            if (string.IsNullOrWhiteSpace(model))
                return "未配置模型名称（Model）";
            if (string.IsNullOrWhiteSpace(apiKey))
                return "未配置 API 密钥（ApiKey）";
            return "";
        }

        /// <summary>
        /// 获取运行时配置（合并顶层字段和活动注册项）
        /// </summary>
        public AiSettings GetEffectiveSettings()
        {
            var effective = new AiSettings
            {
                BaseUrl = this.BaseUrl,
                Model = this.Model,
                ApiKey = this.ApiKey,
                StreamDefault = this.StreamDefault,
                ActiveRegistrationId = this.ActiveRegistrationId
            };

            var activeReg = Registrations?.Find(r => r.Id == ActiveRegistrationId);
            if (activeReg != null)
            {
                if (string.IsNullOrWhiteSpace(effective.BaseUrl))
                    effective.BaseUrl = activeReg.BaseUrl;
                if (string.IsNullOrWhiteSpace(effective.Model))
                    effective.Model = activeReg.Model;
                if (string.IsNullOrWhiteSpace(effective.ApiKey))
                    effective.ApiKey = activeReg.ApiKey;
                if (!effective.StreamDefault)
                    effective.StreamDefault = activeReg.StreamDefault;
            }

            return effective;
        }
    }
}
