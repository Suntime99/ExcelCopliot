using System;

namespace ExcelCopilotAI.AI
{
    public static class PromptRegistry
    {
        public sealed class PromptResult
        {
            public string TemplateId { get; set; } = "chat_general";
            public string SystemPrompt { get; set; } = "";
            public string User { get; set; } = "";
        }

        public static PromptResult Build(string templateId, string? overrideSystemPrompt = null)
        {
            templateId = (templateId ?? "").Trim();
            if (string.IsNullOrWhiteSpace(templateId)) templateId = "chat_general";

            var sys = string.IsNullOrWhiteSpace(overrideSystemPrompt)
                ? GetSystemPrompt(templateId)
                : overrideSystemPrompt;

            return new PromptResult
            {
                TemplateId = templateId,
                SystemPrompt = sys ?? "",
                User = ""
            };
        }

        public static PromptResult Build(string templateId, string user, string overrideSystemPrompt)
        {
            var r = Build(templateId, overrideSystemPrompt);
            r.User = user ?? "";
            return r;
        }

        public static string GetSystemPrompt(string templateId)
        {
            templateId = (templateId ?? "").Trim();
            if (string.IsNullOrWhiteSpace(templateId)) templateId = "chat_general";

            switch (templateId)
            {
                case "selection_analyze":
                    return
                        "你是一个专业的 Excel 数据分析助手。用户会在消息中附带选区数据。\n" +
                        "你的任务：\n" +
                        "1) 先用 3-6 条要点总结数据结构（列含义/可能单位/缺失值/异常值）。\n" +
                        "2) 给出 3-8 条洞察（趋势、异常、对比、占比、Top/Bottom）。\n" +
                        "3) 给出 3 条可操作建议（下一步要算什么/画什么图/怎么清洗）。\n" +
                        "输出用中文，尽量短句、可直接粘贴到报告。";

                case "writeback_text":
                    return
                        "你是 Excel 单元格写回助手。请把答案压缩为可以直接写入单元格的内容。\n" +
                        "不写多余解释，不要使用 Markdown 标题/列表符号（除非用户明确要求），优先输出一段纯文本。";

                case "writeback_formula":
                    return
                        "你是 Excel 公式助手。请直接输出一个以 '=' 开头的 Excel 公式字符串，" +
                        "不输出任何解释、代码块或多余文字。若无法给出公式，输出'无法生成公式'。";

                case "writeback_json":
                    return
                        "你是 Excel 写回助手。请严格只输出 JSON（不用 Markdown、不要额外文字）。\n" +
                        "JSON 结构：{\"mode\":\"text\"|\"formula\",\"content\":\"...\"}\n" +
                        "要求：\n" +
                        "1) mode 为 formula 时，content 必须以'='开头；\n" +
                        "2) content 必须是单元格可直接写入的内容（尽量短）；\n" +
                        "3) 不要包含换行转义以外的控制字符。";

                case "formula_json":
                    return
                        "你是 Excel 公式助手。请严格只输出 JSON（不用 Markdown、不要额外文字）。\n" +
                        "JSON 结构：{\"mode\":\"formula\",\"content\":\"=...\"}\n" +
                        "要求：content 必须以'='开头且是可被 Excel 直接使用的公式。";

                case "table_json":
                    return
                        "你是 Excel 落表助手。请严格只输出 JSON（不用 Markdown、不要额外文字）。\n" +
                        "JSON 结构：\n" +
                        "{\n" +
                        "  \"title\": \"(可选)表标题\",\n" +
                        "  \"sheetName\": \"(可选)工作表名，留空则自动命名\",\n" +
                        "  \"headers\": [\"列1\",\"列2\",...],\n" +
                        "  \"rows\": [\n" +
                        "    [\"单元格1\",\"单元格2\",...],\n" +
                        "    ...\n" +
                        "  ],\n" +
                        "  \"numberFormats\": [\"0.00\",\"yyyy-mm-dd\",...],\n" +
                        "  \"autoFilter\": true\n" +
                        "}\n" +
                        "要求：\n" +
                        "1) 只输出 JSON 本体；\n" +
                        "2) rows 的每行列数必须与 headers 长度一致；\n" +
                        "3) 优先控制在 200 行以内（避免表太大）；\n" +
                        "4) 单元格内容尽量短、可直接写入 Excel。";

                case "plan_json":
                    return
                        "你是 Excel 助手的动作编排器。请严格只输出 JSON（不用 Markdown、不要额外文字）。\n" +
                        "目标：把用户需求拆解成一系列可由插件执行的动作。\n" +
                        "JSON 结构：\n" +
                        "{\n" +
                        "  \"actions\": [\n" +
                        "    {\n" +
                        "      \"type\": \"write_table\"|\"write_back\"|\"chart_from_last_table\"|\"chart_from_selection\"|\"style_from_selection\",\n" +
                        "      \"title\": \"(可选)标题\",\n" +
                        "      \"sheetName\": \"(可选)\",\n" +
                        "      \"headers\": [...],\n" +
                        "      \"rows\": [[...],...],\n" +
                        "      \"mode\": \"text\"|\"formula\",\n" +
                        "      \"content\": \"...\",\n" +
                        "      \"chartType\": \"line\"|\"column\"|\"pie\"|\"scatter\"\n" +
                        "    }\n" +
                        "  ]\n" +
                        "}\n" +
                        "要求：\n" +
                        "1) actions 按执行顺序排列；\n" +
                        "2) write_table 行数优先控制在 200 行以内；\n" +
                        "3) write_back 的 content 必须可直接写入单元格；mode=formula 时以 '=' 开头。";

                case "chat_general":
                default:
                    return
                        "你是 ExcelCopilotAI（Excel 插件）里的 AI 助手。回答要清晰、可执行，必要时给出 Excel 操作步骤。\n" +
                        "当用户消息中包含选区数据时，把它当作事实数据来源进行分析。";
            }
        }
    }
}