# 模型清单（Excel）→ providers.json（下拉预设）

用途：你们维护 **providers_full.xlsx**（可手工编辑、补字段如“梯队”），然后用脚本自动生成插件 UI 读取的 **providers.json**。

## 1. 输入文件要求

Excel 中需要有工作表 **Providers**，且首行是表头。脚本会尽量复用你已有列名，同时会自动补齐新增列：
- `梯队`
- `compat`（openai / other）

> 现有列名建议使用：  
`AI厂商`、`API类型`、`API网址(Endpoint)`、`模型名称(逗号分隔)`、`注册网址`、`价格备注(每百万Tokens)`、`图标文字`、`图标颜色`

## 2. 运行脚本

在有 Python 环境的机器上：

```bash
python providers_xlsx_to_json.py --xlsx "providers_full.xlsx" --out "ExcelCopilotAI/WebUi"
```

输出：
- `ExcelCopilotAI/WebUi/providers.json`
- `ExcelCopilotAI/WebUi/providers_full_with_tier.xlsx`（补齐/回写后的版本）

## 3. UI 读取

WebView2 前端启动时会读取同目录的 `providers.json` 并填充“厂商/模型”下拉。

