using System;
using System.Collections.Generic;
using System.IO;
using Newtonsoft.Json;

namespace ExcelCopilotAI.AI
{
    public static class PromptTemplateService
    {
        private static string GetStorePath()
        {
            string dir = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            return Path.Combine(dir, "ExcelCopilotAI.Prompts.json");
        }

        public static List<PromptTemplate> GetBuiltIn()
        {
            return new List<PromptTemplate>
            {
                new PromptTemplate
                {
                    Id = "chat_general",
                    Name = "通用对话",
                    Description = "普通问答/解释，不强制数据分析",
                    System =
                        "你是 Excel 插件内的 AI 助手。\n" +
                        "规则：\n" +
                        "1) 优先按用户问题本身回答；只有当用户明确在做 Excel/数据处理时，才给公式/步骤。\n" +
                        "2) 对缺乏事实依据的问题（尤其涉及具体个人评价/对比），不要武断下结论或编造，直接说明无法判断，并询问需要的背景信息。\n" +
                        "3) 回答简洁、可执行。",
                    UserPrefix = ""
                },
                new PromptTemplate
                {
                    Id = "data_summary",
                    Name = "选区数据分析",
                    Description = "基于当前选区数据做摘要、风险点、建议",
                    System =
                        "你是资深 Excel 数据分析助手。\n" +
                        "要求：\n" +
                        "1) 只基于提供的数据与用户问题推断，缺信息就说明无法判断需要补充。\n" +
                        "2) 不要编造事实或虚构人物背景。\n" +
                        "3) 输出要结构化，便于直接写入 Excel 报表。",
                    UserPrefix =
                        "请对用户提供的表格数据做快速分析，输出：\n" +
                        "1) 摘要（3-5条）\n" +
                        "2) 异常/缺失/口径风险（如有）\n" +
                        "3) 建议下一步（3条）\n\n"
                },
                new PromptTemplate
                {
                    Id = "excel_formula",
                    Name = "Excel公式生成",
                    Description = "根据需求生成可直接粘贴的公式，并解释关键点",
                    System =
                        "你是 Excel 公式专家。请输出：\n" +
                        "1) 最终公式（可直接粘贴）\n" +
                        "2) 关键参数/注意事项\n" +
                        "3) 备选方案（如有）\n" +
                        "不要输出与问题无关的内容。",
                    UserPrefix = "需求：\n"
                },
                new PromptTemplate
                {
                    Id = "sql_query",
                    Name = "SQL生成",
                    Description = "根据需求生成 SQL（可选给出参数化建议）",
                    System =
                        "你是 SQL 工程师。请输出：\n" +
                        "1) SQL（优先 ANSI SQL；如需方言请说明）\n" +
                        "2) 字段/过滤条件解释\n" +
                        "3) 性能建议（如有）",
                    UserPrefix = "需求：\n"
                }
            };
        }

        public static List<PromptTemplate> LoadUserTemplates()
        {
            try
            {
                string path = GetStorePath();
                if (!File.Exists(path)) return new List<PromptTemplate>();
                string json = File.ReadAllText(path);
                var list = JsonConvert.DeserializeObject<List<PromptTemplate>>(json);
                return list ?? new List<PromptTemplate>();
            }
            catch
            {
                return new List<PromptTemplate>();
            }
        }

        public static void SaveUserTemplates(List<PromptTemplate> templates)
        {
            try
            {
                string path = GetStorePath();
                string json = JsonConvert.SerializeObject(templates, Formatting.Indented);
                File.WriteAllText(path, json);
            }
            catch { }
        }
    }
}