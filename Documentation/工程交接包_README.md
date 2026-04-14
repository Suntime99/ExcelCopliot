# DataTranspose AI 工程交接包（给你另开新工程用）

> 目标：把当前工程的「现状」「可用包」「未完成事项」「关键 SKILL/资料」「经验与教训」整理成可直接接手的一份交接文档。

## 1. 你要拿走什么（建议作为新工程起点）

### 推荐基线包（最新）
- `patch_webview2_ALL_IN_ONE_v21_fix_jobject.zip`
  - 含：注册制模型清单 + DPAPI 加密 ApiKey + WebView2 侧边栏/独立窗口互斥 + UI 紧凑版 + **修复 raw=JObject 导致 type 丢失** + no System.Text.Json（避开 Unsafe 冲突）等。

### 关键说明文档（建议一并拷走）
- `AI_功能与协议说明.md`
- `AI_集成与发布步骤.md`
- `AI_验收清单.md`
- `Excel_Copilot.skill.md`
- `Excel_Copilot_方案与实现步骤.md`

> 这些文件在你当前文件夹根目录 `/workspace` 下都能找到。

## 2. 当前已实现的核心能力（按“可交付”口径）

### 2.1 WebView2 通讯稳定性（Host ↔ JS）
- 兼容 `postMessage(object)` 与 `postMessage(JSON.stringify(object))`
- 增加诊断日志（type/requestId）用于定位“按钮没反应/保存没生效”
- **修复：raw=JObject 时读取不到 type**（v21）

### 2.2 运行时依赖稳定性
- **移除 System.Text.Json**（避免 `System.Runtime.CompilerServices.Unsafe` 版本冲突 0x80131040）
- JSON 统一使用 `JavaScriptSerializer`（System.Web.Extensions）

### 2.3 “登记制/注册制”模型管理（核心 UX 改版）
- 内置 providers.json 作为“候选名单”（减少手工录入）
- 新增「已注册清单」（支持同一模型多账号）
  - 字段：vendor / model / endpoint / alias / remark
  - ApiKey：DPAPI(CurrentUser) 加密保存；UI 只显示末 4 位用于识别
- 顶部“当前模型”选择器：显示**已注册**项（你要求“失败成功随机也要显示注册项”）
- “模型”按钮打开注册清单：新增、双击编辑、设为当前、验证、删除

### 2.4 侧边栏与独立窗口互斥（避免资源争用/体验混乱）
- 打开独立窗口 → 自动隐藏侧边栏面板
- 打开侧边栏面板 → 自动关闭独立窗口
- 修复：CustomTaskPane 标题空字符串导致 Ribbon 无响应（改为最短 `"AI"`）

### 2.5 潜在“卡死/死锁”修复（WebView2）
- 侧边栏与独立窗口使用不同 `UserDataFolder`：
  - `...\\ExcelCopilotAI\\WebView2Pane`
  - `...\\ExcelCopilotAI\\WebView2Window`

### 2.6 COPLIT UDF（已加骨架）
- `=COPLIT(prompt, mode, range)`（mode：text/json/formula）
- 支持上下文引用、缓存、限流、历史（用 AiSettings 的 UDF 字段）

## 3. 未完成/待确认事项（新工程优先级建议）

### P0（必须先确认）
1) **注册清单保存是否在目标机器上稳定落盘**
   - 落盘：`%LocalAppData%\\ExcelCopilotAI\\AiSettings.json`
   - 关注：企业环境策略/杀软导致写文件失败、DPAPI 失败
2) **providers.json 的加载失败兜底策略**
   - 已做：确保打开注册弹窗时 await loadProviders；若读不到则允许手填 endpoint/model
   - 建议：在 UI 显示更明确错误（例如“providers.json 未找到”）
3) **诊断日志完善**
   - 当前：能打印 `<=JS type=... rid=... len=...`
   - 建议：对 UPSERT/TEST/SET_ACTIVE 保存后，打印“写入 AiSettings.json 成功/失败”与异常信息（不含 ApiKey）

### P1（体验收口）
4) “紧凑/极简”两档密度切换（左栏仅图标 vs 图标+两字）
5) 将旧版“手工配置”（baseUrl/model/apiKey）入口彻底降级为高级入口，避免和注册制混淆
6) AI_RUN/TEST/自检流程统一使用“当前注册项”（当前已切到注册项，但旧自检路径建议清理）

### P2（功能增强）
7) 注册项支持导入/导出（不含 ApiKey 或可选加密导出）
8) 注册项支持“默认模板/默认流式/默认写回行为”按注册项覆盖

## 4. SKILL / 资料索引（你另开工程时直接拷走）

- `Excel_Copilot.skill.md`：技能说明/使用方式（你们内部口径）
- `AI_功能与协议说明.md`：前后端消息协议、动作卡片等
- `AI_集成与发布步骤.md`：打包、发布、WebUi 部署路径说明
- `AI_验收清单.md`：验收项
- `out_webui/providers.json`：模型清单（可作为 providers.json 的来源）
- `providers_full_with_tier.xlsx`：更完整模型清单源（需转换）
- `providers_xlsx_to_json.py` / `Tools/providers_xlsx_to_json.py`：Excel→JSON 转换工具

## 5. 经验与教训（非常关键，避免你新工程再踩）

1) **不要在 Excel-DNA 环境里依赖 System.Text.Json**
   - 典型坑：Unsafe 版本冲突（0x80131040），导致 JS↔Host 全面失效（bad json / SendToJs error）
   - 解决：改用 .NET Framework 自带 JavaScriptSerializer 或显式锁定依赖版本并做 bindingRedirect（但后者更容易被环境打爆）

2) **WebView2 的 UserDataFolder 不能让两个 WebView 实例共用（特别是 pane + window 并存）**
   - 否则容易出现锁竞争/卡死（用户感知就是“死锁”）

3) **CustomTaskPane 的标题不要置空**
   - 在部分环境会导致 Ribbon 点击无响应/创建失败

4) **Host 端解析消息必须兼容“奇怪的类型”**
   - 真实发生：rawObj = JObject（Newtonsoft），导致取不到 type → 所有按钮没反应
   - 解决：反射兼容 JObject 转 Dictionary（不引入强依赖）

5) **UX 以“注册制”收口，避免每次启动都重新配置**
   - 对话页只做“选择当前注册项/对话”
   - 注册/查看/修改集中在“模型管理”弹窗

## 6. 打包建议（新工程）

推荐把发布物统一成：
- `WebUi/`：index.html + providers.json（构建产物）
- `*.xll` + `*.xll.config`（确保引用与 bindingRedirect 一致）
- 可选：把 `AiHost.log` 的路径/开关写在文档里（方便线上排障）

