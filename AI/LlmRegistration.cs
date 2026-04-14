using System;
using Newtonsoft.Json;

namespace ExcelCopilotAI.AI
{
    /// <summary>
    /// LLM 注册信息模型（登记制/注册制模型管理）
    /// </summary>
    public class LlmRegistration
    {
        public string Id { get; set; } = Guid.NewGuid().ToString("N");
        public string Alias { get; set; } = "";

        /// <summary>厂商名称（JS 端发送 vendor 字段，映射到此属性）</summary>
        [JsonProperty("vendor")]
        public string ProviderName { get; set; } = "";

        public string BaseUrl { get; set; } = "";
        public string Model { get; set; } = "";

        /// <summary>
        /// API Key 明文（运行时使用）
        /// 注意：不能使用 [JsonIgnore]，否则 JS 发来的 apiKey 也会被忽略（反序列化也被阻止）
        /// 改用 ShouldSerialize 方法控制：序列化到文件时跳过，但反序列化时正常接收
        /// </summary>
        [JsonProperty("apiKey")]
        public string ApiKey { get; set; } = "";

        /// <summary>序列化时跳过 ApiKey 明文（写入 JSON 文件时不暴露）</summary>
        public bool ShouldSerializeApiKey()
        {
            return false;
        }

        public string ApiKeyEncrypted { get; set; } = "";
        public bool IsOpenAiCompatible { get; set; } = true;
        public bool StreamDefault { get; set; } = true;
        public string Icon { get; set; } = "";
        public string Notes { get; set; } = "";
        public long CreatedAt { get; set; } = DateTimeOffset.Now.ToUnixTimeMilliseconds();
        public long UpdatedAt { get; set; } = DateTimeOffset.Now.ToUnixTimeMilliseconds();

        /// <summary>
        /// API Key 是否已配置（序列化时输出给 JS 端，用于 UI 状态指示）
        /// </summary>
        [JsonProperty("apiKeyConfigured")]
        public bool ApiKeyConfigured => !string.IsNullOrWhiteSpace(ApiKey) || !string.IsNullOrWhiteSpace(ApiKeyEncrypted);
    }
}
