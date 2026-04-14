# DataTranspose AI 集成与发布步骤（建议）

> 适用范围：当前实现为 **OpenAI 兼容接口（/v1/chat/completions）**。  
> 不包含：非 OpenAI 兼容厂商直连适配（需另开 Provider 适配层）。

## 1. 复制文件（按文件夹覆盖）
将补丁包中的以下目录合并到项目中（同名文件按补丁覆盖）：
- `ExcelCopilotAI/AI/`
- `ExcelCopilotAI/WebView/`
- `ExcelCopilotAI/ExcelIntegration/`
- `ExcelCopilotAI/WebUi/`（至少包含 `index.html` 与 `providers.json`）
- `Tools/`（可选：模型清单转换脚本）

> 说明：`ExcelIntegration` 中相关服务已设为 `internal`，避免 Excel-DNA 自动注册为 UDF 引发 “Repeated function name” 警告。

## 2. 确认 WebUi 发布路径
宿主控件 `AiChatPane` / `AiChatWindow` 会读取：
`<插件目录>/WebUi/`

请确保发布产物中包含：
- `WebUi/index.html`
- `WebUi/providers.json`
- 以及你们前端页面依赖的静态资源（如未来拆分为多文件）

## 3. 运行环境要求
- Windows 已安装 **Microsoft Edge WebView2 Runtime**
- 当前用户目录可写：`%LocalAppData%\\ExcelCopilotAI\\WebView2`（WebView2 UserDataFolder）

## 4. 配置文件位置
AI 配置保存到本机：
`%LocalAppData%\\ExcelCopilotAI\\AiSettings.json`

包含（示例字段）：
- `baseUrl` / `model` / `apiKey`
- `streamDefault`
- `selectionMaxRows` / `selectionMaxCols`
- `historyEnabled` / `historyMax`
- `defaultTemplateId`
- `customPrompts`（按模板覆盖系统提示词）

## 5. 建议的发布验证
1) 打开 Excel → 打开 AI 面板（任务窗格/独立窗口）  
2) 设置：选择厂商/模型，保存，测试连接  
3) 日志 → 自检：跑一键自检  
4) 按《AI_验收清单.md》抽查关键链路

