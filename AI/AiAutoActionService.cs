using System;
using ExcelCopilotAI.WebView;

namespace ExcelCopilotAI.AI
{
    /// <summary>
    /// AI 自动动作服务（选区自动分析等）
    /// </summary>
    public static class AiAutoActionService
    {
        /// <summary>
        /// 请求分析当前选区（由前端触发，此处仅记录日志）
        /// </summary>
        public static void RequestAnalyzeSelection()
        {
            AiHostLog.Info("AutoAction: 选区分析请求已触发（将由前端发起 AI 对话）");
        }
    }
}
