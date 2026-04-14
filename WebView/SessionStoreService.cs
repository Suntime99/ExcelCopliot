using System;
using System.Collections.Generic;
using System.IO;
using Newtonsoft.Json;

namespace ExcelCopilotAI.WebView
{
    /// <summary>
    /// 会话持久化服务
    /// </summary>
    public static class SessionStoreService
    {
        public sealed class ChatMessageDto
        {
            public string id { get; set; } = Guid.NewGuid().ToString();
            public string role { get; set; } = "ai"; // ai/user
            public string text { get; set; } = "";
            public string templateId { get; set; } = "";
            public long ts { get; set; } = DateTimeOffset.Now.ToUnixTimeMilliseconds();
        }

        public sealed class ChatSessionDto
        {
            public string id { get; set; } = Guid.NewGuid().ToString();
            public string name { get; set; } = "未命名会话";
            public long createdAt { get; set; } = DateTimeOffset.Now.ToUnixTimeMilliseconds();
            public long updatedAt { get; set; } = DateTimeOffset.Now.ToUnixTimeMilliseconds();
            public List<ChatMessageDto> messages { get; set; } = new List<ChatMessageDto>();
        }

        private static readonly object _fileLock = new object();
        private const int MaxMessagesPerSession = 500;
        private const int MaxSessions = 50;

        private static string GetStorePath()
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "ExcelCopilotAI",
                "Sessions");
            Directory.CreateDirectory(dir);
            return Path.Combine(dir, "sessions.json");
        }

        public static List<ChatSessionDto> Load()
        {
            string path = GetStorePath();
            if (!File.Exists(path)) return new List<ChatSessionDto>();
            try
            {
                lock (_fileLock)
                {
                    string json = File.ReadAllText(path);
                    var list = JsonConvert.DeserializeObject<List<ChatSessionDto>>(json) ?? new List<ChatSessionDto>();
                    foreach (var s in list)
                    {
                        if (s.messages != null && s.messages.Count > MaxMessagesPerSession)
                            s.messages = s.messages.GetRange(s.messages.Count - MaxMessagesPerSession, MaxMessagesPerSession);
                    }
                    return list;
                }
            }
            catch (Exception ex)
            {
                AiHostLog.Error("加载会话失败: " + ex.Message);
                return new List<ChatSessionDto>();
            }
        }

        public static void Save(List<ChatSessionDto> sessions)
        {
            sessions ??= new List<ChatSessionDto>();
            if (sessions.Count > MaxSessions)
                sessions = sessions.GetRange(sessions.Count - MaxSessions, MaxSessions);

            lock (_fileLock)
            {
                try
                {
                    string path = GetStorePath();
                    string json = JsonConvert.SerializeObject(sessions, Formatting.Indented);
                    File.WriteAllText(path, json);
                }
                catch (Exception ex)
                {
                    AiHostLog.Error("保存会话失败: " + ex.Message);
                }
            }
        }

        public static string ExportToExportsFolder(List<ChatSessionDto> sessions)
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "ExcelCopilotAI",
                "Exports");
            Directory.CreateDirectory(dir);
            string path = Path.Combine(dir, "Copilot_Sessions_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".json");
            string json = JsonConvert.SerializeObject(sessions ?? new List<ChatSessionDto>(), Formatting.Indented);
            File.WriteAllText(path, json);
            return path;
        }

        public static List<ChatSessionDto> ImportFromFile(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                throw new FileNotFoundException("未找到会话文件");
            if (Path.GetExtension(filePath).ToLowerInvariant() != ".json")
            {
                throw new ArgumentException("仅支持导入 .json 文件");
            }
            string json = File.ReadAllText(filePath);
            return JsonConvert.DeserializeObject<List<ChatSessionDto>>(json) ?? new List<ChatSessionDto>();
        }
    }
}
