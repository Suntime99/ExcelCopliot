import json
import re
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter


def header_map(ws):
    m = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(1, c).value
        if v:
            m[str(v).strip()] = c
    return m


def ensure_col(ws, name, inherit_from_col=1):
    hm = header_map(ws)
    if name in hm:
        return hm[name]
    col = ws.max_column + 1
    ws.cell(1, col).value = name
    src = ws.cell(1, inherit_from_col)
    dst = ws.cell(1, col)
    if src.has_style:
        dst._style = src._style
    dst.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    return col


def autofit(ws, max_w=70):
    for col_idx in range(1, ws.max_column + 1):
        mx = 0
        for r in range(1, ws.max_row + 1):
            v = ws.cell(row=r, column=col_idx).value
            s = "" if v is None else str(v)
            mx = max(mx, len(s))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(mx + 2, 10), max_w)


def split_models(s: str):
    if not s:
        return []
    out = []
    for p in re.split(r"[,\n，;；]+", str(s)):
        p = p.strip()
        if p:
            out.append(p)
    return out


def tier_rank(tier: str) -> int:
    t = (tier or "").strip()
    if t == "一线":
        return 1
    if t == "聚合":
        return 2
    if t == "二线":
        return 3
    return 9


def main():
    in_xlsx = Path("/workspace/providers_full.xlsx")
    if not in_xlsx.exists():
        raise FileNotFoundError("找不到 /workspace/providers_full.xlsx")

    wb = load_workbook(in_xlsx)
    if "Providers" not in wb.sheetnames:
        raise RuntimeError("未找到工作表 Providers")
    ws = wb["Providers"]

    hm = header_map(ws)
    col_vendor = hm.get("AI厂商") or 1
    col_models = hm.get("模型名称(逗号分隔)") or ensure_col(ws, "模型名称(逗号分隔)")

    # 配置页相关字段（新增）
    col_tier = hm.get("梯队") or ensure_col(ws, "梯队")
    col_compat = hm.get("compat") or ensure_col(ws, "compat")
    col_priority = hm.get("优先级") or ensure_col(ws, "优先级")
    col_default_model = hm.get("默认模型") or ensure_col(ws, "默认模型")
    col_visible = hm.get("是否显示") or ensure_col(ws, "是否显示")
    col_notes = hm.get("配置提示") or ensure_col(ws, "配置提示")

    for r in range(2, ws.max_row + 1):
        vendor = (ws.cell(r, col_vendor).value or "").strip()
        if not vendor:
            continue

        models = split_models(ws.cell(r, col_models).value or "")

        # 默认模型：第一项
        if not (ws.cell(r, col_default_model).value or "").strip():
            ws.cell(r, col_default_model).value = models[0] if models else ""

        # 是否显示：默认是
        if (ws.cell(r, col_visible).value is None) or str(ws.cell(r, col_visible).value).strip() == "":
            ws.cell(r, col_visible).value = "是"

        # 优先级：按梯队排序
        tier = str(ws.cell(r, col_tier).value or "").strip()
        if tier:
            if not (ws.cell(r, col_priority).value or "").strip():
                ws.cell(r, col_priority).value = tier_rank(tier)

        # 配置提示：根据 compat
        compat = str(ws.cell(r, col_compat).value or "").strip().lower()
        if not (ws.cell(r, col_notes).value or "").strip():
            if compat == "openai":
                ws.cell(r, col_notes).value = "OpenAI兼容：可直接配置 baseUrl=/v1 + Bearer ApiKey"
            else:
                ws.cell(r, col_notes).value = "非OpenAI兼容：需适配/网关后再用（此处仅作目录）"

    # 排版：长文本列换行
    for c in [col_models, col_notes]:
        for r in range(2, ws.max_row + 1):
            ws.cell(r, c).alignment = Alignment(wrap_text=True, vertical="top")

    ws.freeze_panes = "A2"
    autofit(ws, max_w=70)
    ws.column_dimensions[get_column_letter(col_models)].width = 55
    ws.column_dimensions[get_column_letter(col_notes)].width = 55

    out_xlsx = Path("/workspace/providers_full_config_fields.xlsx")
    wb.save(out_xlsx)

    # 导出 JSON（给 UI 下拉/展示）
    hm2 = header_map(ws)
    col_endpoint = hm2.get("API网址(Endpoint)")
    col_signup = hm2.get("注册网址")
    col_price = hm2.get("价格备注(每百万Tokens)")
    col_icon_text = hm2.get("图标文字")
    col_icon_color = hm2.get("图标颜色")

    providers = []
    for r in range(2, ws.max_row + 1):
        vendor = (ws.cell(r, col_vendor).value or "").strip()
        if not vendor:
            continue
        providers.append(
            dict(
                vendor=vendor,
                tier=str(ws.cell(r, col_tier).value or "").strip(),
                compat=str(ws.cell(r, col_compat).value or "").strip(),
                priority=int(ws.cell(r, col_priority).value or 9),
                visible=str(ws.cell(r, col_visible).value or "是").strip(),
                defaultModel=str(ws.cell(r, col_default_model).value or "").strip(),
                endpoint=str(ws.cell(r, col_endpoint).value or "").strip() if col_endpoint else "",
                models=split_models(ws.cell(r, col_models).value or ""),
                signupUrl=str(ws.cell(r, col_signup).value or "").strip() if col_signup else "",
                pricingNotePer1M=str(ws.cell(r, col_price).value or "").strip() if col_price else "",
                iconText=str(ws.cell(r, col_icon_text).value or "").strip() if col_icon_text else vendor[:3],
                iconColor=str(ws.cell(r, col_icon_color).value or "").strip() if col_icon_color else "#2563EB",
                configHint=str(ws.cell(r, col_notes).value or "").strip(),
            )
        )

    out_json = Path("/workspace/providers_config_fields.json")
    out_json.write_text(
        json.dumps(
            {
                "version": datetime.now().strftime("%Y-%m"),
                "source": "从 providers_full.xlsx 自动补齐配置字段后导出",
                "providers": providers,
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )

    print("Wrote:", out_xlsx)
    print("Wrote:", out_json)


if __name__ == "__main__":
    main()

