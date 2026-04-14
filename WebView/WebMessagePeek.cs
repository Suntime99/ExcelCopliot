using System;
using System.Collections.Generic;
using ExcelCopilotAI.AI;

namespace ExcelCopilotAI.WebView
{
    internal static class WebMessagePeek
    {
        public static void TryLogInbound(string webMessageAsJson)
        {
            try
            {
                string type = "";
                string rid = "";

                var obj = JsonCompat.Deserialize(webMessageAsJson);
                Dictionary<string, object> root = null;
                if (obj is Dictionary<string, object> d)
                {
                    root = d;
                }
                else if (obj is string inner && !string.IsNullOrWhiteSpace(inner))
                {
                    root = JsonCompat.DeserializeDict(inner);
                }

                if (root != null)
                {
                    type = JsonCompat.GetString(root, "type", "");
                    rid = JsonCompat.GetString(root, "requestId", "");
                }

                if (!string.IsNullOrWhiteSpace(type) || !string.IsNullOrWhiteSpace(rid))
                {
                    AiHostLog.Info($"<=JS type={type} rid={rid} len={(webMessageAsJson?.Length ?? 0)}");
                }
            }
            catch (Exception ex) { AiHostLog.Warn("WebMessagePeek error: " + ex.Message); }
        }
    }
}

