using Newtonsoft.Json;

namespace ExcelCopilotAI.AI
{
    public sealed class PromptTemplate
    {
        [JsonProperty("id")]
        public string Id { get; set; } = "";

        [JsonProperty("name")]
        public string Name { get; set; } = "";

        [JsonProperty("description")]
        public string Description { get; set; } = "";

        [JsonProperty("system")]
        public string System { get; set; } = "";

        [JsonProperty("userPrefix")]
        public string UserPrefix { get; set; } = "";
    }
}

