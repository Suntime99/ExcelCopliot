namespace ExcelCopilotAI.WebView
{
    /// <summary>
    /// JS 与 Host 之间的消息协议定义
    /// </summary>
    public static class WebMessageProtocol
    {
        // JS -> Host
        public enum JsToHostType
        {
            UI_READY,
            LOAD_SETTINGS,
            SAVE_SETTINGS,
            UPSERT_LLM_REGISTRATION,
            DELETE_LLM_REGISTRATION,
            SET_ACTIVE_LLM,
            TEST_LLM_REGISTRATION,
            GET_SELECTION_CONTEXT,
            AI_RUN,
            CANCEL,
            CLEAR_HISTORY,
            OPEN_INDEPENDENT_WINDOW,
            WRITE_REPORT_SHEET,
            WRITE_TABLE_SHEET,
            WRITE_BACK_CELL,
            TEST_CONNECTION,
            CHART_PREVIEW,
            CHART_PREVIEW_FROM_SHEET,
            APPLY_CHART_PREVIEW,
            CANCEL_CHART_PREVIEW,
            STYLE_PREVIEW,
            APPLY_STYLE_PREVIEW,
            CANCEL_STYLE_PREVIEW,
            SAVE_SESSION,
            LOAD_SESSION
        }

        // Host -> JS
        public enum HostToJsType
        {
            SETTINGS_LOADED,
            SELECTION_CONTEXT,
            AI_STREAM_DELTA,
            AI_DONE,
            AI_ERROR,
            REPORT_WRITTEN,
            TABLE_WRITTEN,
            TEST_RESULT,
            HISTORY_CLEARED,
            CHART_PREVIEW_RESULT,
            CHART_CREATED,
            STYLE_PREVIEW_RESULT,
            STYLE_APPLIED,
            WRITE_BACK_DONE,
            CHART_PREVIEW_CANCELLED,
            STYLE_PREVIEW_CANCELLED,
            OPEN_INDEPENDENT_WINDOW_DONE,
            SESSION_LOADED
        }

        public sealed class JsToHostMessage
        {
            public string Type { get; set; } = "";
            public string? RequestId { get; set; }
            public object? Payload { get; set; }
        }
    }
}
