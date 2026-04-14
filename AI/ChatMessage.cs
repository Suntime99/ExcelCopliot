namespace ExcelCopilotAI.AI
{
    /// <summary>
    /// 聊天消息模型
    /// </summary>
    public class ChatMessage
    {
        public string Role { get; set; } = "user"; // system / user / assistant
        public string Content { get; set; } = "";
    }
}
