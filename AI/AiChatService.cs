using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace ExcelCopilotAI.AI
{
    public static class AiChatService
    {
        private static readonly OpenAICompatibleProvider Provider = new OpenAICompatibleProvider();
        private static readonly ConcurrentDictionary<string, CancellationTokenSource> Tokens = new ConcurrentDictionary<string, CancellationTokenSource>();

        public sealed class ChatHistoryItem
        {
            public string Role { get; set; } = "user";
            public string Content { get; set; } = "";
        }

        public static void Cancel(string requestId)
        {
            if (string.IsNullOrWhiteSpace(requestId)) return;
            if (Tokens.TryRemove(requestId, out var cts))
            {
                try { cts.Cancel(); } catch { }
                try { cts.Dispose(); } catch { }
            }
        }

        public static Task RunAsync(
            string requestId,
            string templateId,
            string userText,
            bool stream,
            Action<string> onDelta,
            Action<string> onDone,
            Action<string> onError,
            string selectionContext = null,
            ChatHistoryItem[] history = null)
        {
            Cancel(requestId);
            var cts = new CancellationTokenSource();
            Tokens[requestId] = cts;

            return Task.Run(async () =>
            {
                try
                {
                    var settings = AiSettingsService.Load();
                    var prompt = PromptRegistry.Build(templateId, userText, selectionContext);
                    
                    IReadOnlyList<ChatMessage>? chatHistory = null;
                    if (history != null)
                    {
                        chatHistory = history.Select(h => new ChatMessage { Role = h.Role, Content = h.Content }).ToList();
                    }
                    
                    await Provider.RunAsync(settings, prompt.User, stream, onDelta, onDone, onError, cts.Token, chatHistory);
                }
                finally
                {
                    Cancel(requestId);
                }
            });
        }
    }
}
