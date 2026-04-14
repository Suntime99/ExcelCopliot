# DataTranspose AI 功能与协议说明（当前版本）

## 1. 模板（templateId）
前端 `tplSel` 会将 `templateId` 透传给 Host，Host 注入系统提示词并请求模型。

已内置模板：
- `chat_general`：通用对话
- `selection_analyze`：选区分析（TSV）
- `writeback_text`：写回文本（纯文本）
- `writeback_formula`：写回公式（仅输出 `=...`）
- `writeback_json`：写回 JSON（`{mode,content}`）
- `formula_json`：公式 JSON（`{mode:"formula",content:"=..."}`）
- `table_json`：落表 JSON（`{title,sheetName,headers,rows,...}`）
- `plan_json`：编排 JSON（`{actions:[...]}` → 前端动作卡片逐步执行）

## 2. 结构化输出（JSON）
### 2.1 写回
`writeback_json / formula_json` 返回 JSON 后：
- 前端解析 → 弹“操作卡片”确认
- 调用 `WRITE_BACK_CELL` 写入活动单元格

### 2.2 落表
`table_json` 返回 JSON 后：
- 前端弹“生成工作表”卡片
- 调用 `WRITE_TABLE_SHEET` 写入新工作表并套 Office 蓝样式

支持可选字段：
- `numberFormats`: string[]（与 headers 等长，Excel NumberFormat）
- `autoFilter`: boolean（默认 true）

## 3. 编排（plan_json）
模型输出：
```json
{"actions":[{"type":"write_table", "...": "..."}]}
```

前端将每个 action 转为“执行动作”卡片（执行/跳过），默认每步确认。

已支持的 action.type：
- `write_table`
- `write_back`
- `style_from_selection`
- `chart_from_selection`
- `chart_from_last_table`

## 4. 消息协议（JS ↔ Host）
### 4.1 JS → Host（新增/关键）
- `AI_RUN` / `CANCEL`
- `GET_SELECTION_CONTEXT`
- `WRITE_BACK_CELL`
- `WRITE_REPORT_SHEET`
- `WRITE_TABLE_SHEET`
- `STYLE_PREVIEW` / `APPLY_STYLE_PREVIEW` / `CANCEL_STYLE_PREVIEW`
- `CHART_PREVIEW` / `CHART_PREVIEW_FROM_SHEET` / `APPLY_CHART_PREVIEW` / `CANCEL_CHART_PREVIEW`
- `CLEAR_HISTORY`
- `OPEN_INDEPENDENT_WINDOW`

### 4.2 Host → JS（新增/关键）
- `AI_STREAM_DELTA` / `AI_DONE` / `AI_ERROR`
- `SELECTION_CONTEXT`
- `REPORT_WRITTEN` / `TABLE_WRITTEN`
- `TEST_RESULT`
- `STYLE_PREVIEW_RESULT` / `STYLE_APPLIED`
- `CHART_PREVIEW_RESULT` / `CHART_CREATED`
- `HISTORY_CLEARED`

## 5. 自检/统计
- 日志面板提供：复制/清空/统计/自检
- 统计：基于前端本次会话记录（token 为估算值：约 `chars/4`）
- 自检：测试连接、非流式、流式、落表（落表后可继续点卡片生成图表）

