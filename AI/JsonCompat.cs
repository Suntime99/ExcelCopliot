using System;
using System.Collections.Generic;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using ExcelCopilotAI.WebView;

namespace ExcelCopilotAI.AI
{
    /// <summary>
    /// JSON 序列化/反序列化兼容层
    /// 统一使用 Newtonsoft.Json，避免 System.Text.Json 在 Excel-DNA 环境中的兼容问题
    /// </summary>
    public static class JsonCompat
    {
        public static string Serialize(object obj)
        {
            if (obj == null) return "null";
            if (obj is string s) return s;
            return JsonConvert.SerializeObject(obj);
        }

        public static object Deserialize(string json)
        {
            if (string.IsNullOrWhiteSpace(json)) return null;
            return JsonConvert.DeserializeObject(json);
        }

        public static T Deserialize<T>(string json) where T : class
        {
            if (string.IsNullOrWhiteSpace(json)) return null;
            try { return JsonConvert.DeserializeObject<T>(json); }
            catch (Exception ex) { AiHostLog.Warn("Deserialize<T> failed: " + ex.Message); return null; }
        }

        public static Dictionary<string, object> DeserializeDict(string json)
        {
            if (string.IsNullOrWhiteSpace(json)) return new Dictionary<string, object>();
            try
            {
                // 兼容 JObject 和普通 Dictionary 两种反序列化结果
                var obj = JsonConvert.DeserializeObject(json);
                if (obj is JObject jObj)
                {
                    var dict = new Dictionary<string, object>();
                    foreach (var prop in jObj.Properties())
                    {
                        dict[prop.Name] = prop.Value?.ToObject<object>();
                    }
                    return dict;
                }
                if (obj is Dictionary<string, object> d)
                    return d;
                return new Dictionary<string, object>();
            }
            catch (Exception ex) { AiHostLog.Warn("DeserializeDict failed: " + ex.Message); return new Dictionary<string, object>(); }
        }

        public static string GetString(Dictionary<string, object> dict, string key, string defaultValue = null)
        {
            if (dict == null || !dict.TryGetValue(key, out var val)) return defaultValue ?? "";
            if (val == null) return defaultValue ?? "";
            return val.ToString();
        }

        /// <summary>
        /// 从 Dictionary 中提取嵌套的 payload 字典
        /// </summary>
        public static Dictionary<string, object> GetPayloadDict(Dictionary<string, object> dict)
        {
            if (dict == null || !dict.TryGetValue("payload", out var p)) return new Dictionary<string, object>();
            if (p == null) return new Dictionary<string, object>();
            if (p is Dictionary<string, object> d) return d;
            if (p is JObject jObj)
            {
                var result = new Dictionary<string, object>();
                foreach (var prop in jObj.Properties())
                    result[prop.Name] = prop.Value?.ToObject<object>();
                return result;
            }
            // 尝试将任意对象序列化再反序列化为字典
            try
            {
                var json = JsonConvert.SerializeObject(p);
                return DeserializeDict(json);
            }
            catch (Exception ex) { AiHostLog.Warn("GetPayloadDict failed: " + ex.Message); return new Dictionary<string, object>(); }
        }
    }
}
