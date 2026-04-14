# 未完成事项 / TODO（新工程建议顺序）

## P0（必须先做）
1. **确认注册清单能稳定保存**
   - 现象：用户点击“保存”无效、重启丢失、顶部下拉没内容
   - 需要检查：
     - `%LocalAppData%\\ExcelCopilotAI\\AiSettings.json` 是否写入
     - 是否被企业策略/杀软阻止写文件
     - DPAPI(CurrentUser) 是否被策略禁用

2. **确认 Host ↔ WebUi 消息类型总能解析到 type**
   - 已修：raw=JObject 兼容（v21）
   - 仍建议：对所有 inbound/outbound 做最小结构日志（type、rid、payload keys）

3. **确认 WebView2 双实例（pane/window）不会卡死**
   - 已修：分离 WebView2Pane/WebView2Window 的 UserDataFolder（v20）
   - 建议：加入“启动超时/失败回退”，并在 UI 提示“WebView2 初始化失败原因”

## P1（体验收口）
4. 注册项列表支持排序/搜索（按别名、厂商、模型）
5. “紧凑/极简”两档密度开关（尤其是侧边栏）
6. 把旧版 baseUrl/model/apiKey 手工配置入口标记为“高级”，避免用户误入

## P2（增强）
7. 注册项导入/导出（apiKey 可选导出/导入，必须二次确认）
8. 按注册项保存默认模板/默认流式/写回策略

