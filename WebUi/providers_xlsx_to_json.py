import argparse
import json
import re
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter


def _header_map(ws):
    m = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(1, c).value
        if v:
            m[str(v).strip()] = c
    return m


def _ensure_col(ws, name, inherit_from_col=1):
    hm = _header_map(ws)
    if name in hm:
        return hm[name]
    col = ws.max_column + 1
    ws.cell(1, col).value = name
    # inherit header style
    src = ws.cell(1, inherit_from_col)
    dst = ws.cell(1, col)
    if src.has_style:
        dst._style = src._style
    dst.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    return col


def _autofit(ws, max_w=70):
    for col_idx in range(1, ws.max_column + 1):
        mx = 0
        for r in range(1, ws.max_row + 1):
            v = ws.cell(row=r, column=col_idx).value
            s = "" if v is None else str(v)
            mx = max(mx, len(s))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(mx + 2, 10), max_w)


def _norm_endpoint(s: str) -> str:
    s = (s or "").strip()
    if not s:
        return ""
    s = re.sub(r"/chat/completions$", "", s, flags=re.I)
    s = re.sub(r"/openai/v1/chat/completions$", "/openai/v1", s, flags=re.I)
    return s


def _split_models(s: str):
    if not s:
        return []
    out = []
    for p in re.split(r"[,\n，;；]+", str(s)):
        p = p.strip()
        if p:
            out.append(p)
    return out


def _infer_compat(api_type: str, endpoint: str) -> str:
    t = (api_type or "").lower()
    ep = (endpoint or "").lower()
    if "openai" in t or "/v1" in ep or "/openai/v1" in ep:
        return "openai"
    return "other"


def _infer_tier(vendor: str, api_type: str) -> str:
    v = (vendor or "").lower()
    if "聚合" in (vendor or ""):
        return "聚合"
    tier1_kw = ["openai", "anthropic", "google", "deepseek", "mistral", "moonshot", "kimi", "智谱", "glm", "qwen", "阿里"]
    if any(k in v for k in tier1_kw):
        return "一线"
    return "二线"


def convert(xlsx_path: Path, out_dir: Path):
    wb = load_workbook(xlsx_path)
    if "Providers" not in wb.sheetnames:
        raise RuntimeError("未找到工作表：Providers")
    ws = wb["Providers"]
    hm = _header_map(ws)

    # required columns (try to reuse existing names)
    col_vendor = hm.get("AI厂商") or _ensure_col(ws, "AI厂商")
    col_api_type = hm.get("API类型") or _ensure_col(ws, "API类型")
    col_endpoint = hm.get("API网址(Endpoint)") or _ensure_col(ws, "API网址(Endpoint)")
    col_models = hm.get("模型名称(逗号分隔)") or _ensure_col(ws, "模型名称(逗号分隔)")
    col_signup = hm.get("注册网址") or _ensure_col(ws, "注册网址")
    col_price = hm.get("价格备注(每百万Tokens)") or _ensure_col(ws, "价格备注(每百万Tokens)")
    col_icon_text = hm.get("图标文字") or _ensure_col(ws, "图标文字")
    col_icon_color = hm.get("图标颜色") or _ensure_col(ws, "图标颜色")

    # new columns for config page
    col_compat = hm.get("compat") or _ensure_col(ws, "compat")
    col_tier = hm.get("梯队") or _ensure_col(ws, "梯队")

    providers = []
    for r in range(2, ws.max_row + 1):
        vendor = (ws.cell(r, col_vendor).value or "").strip()
        if not vendor:
            continue
        api_type = str(ws.cell(r, col_api_type).value or "").strip()
        endpoint = _norm_endpoint(str(ws.cell(r, col_endpoint).value or "").strip())
        models_raw = str(ws.cell(r, col_models).value or "").strip()
        signup = str(ws.cell(r, col_signup).value or "").strip()
        price = str(ws.cell(r, col_price).value or "").strip()
        icon_text = str(ws.cell(r, col_icon_text).value or "").strip()
        icon_color = str(ws.cell(r, col_icon_color).value or "").strip()

        compat = str(ws.cell(r, col_compat).value or "").strip().lower()
        if not compat:
            compat = _infer_compat(api_type, endpoint)
            ws.cell(r, col_compat).value = compat

        tier = str(ws.cell(r, col_tier).value or "").strip()
        if not tier:
            tier = _infer_tier(vendor, api_type)
            ws.cell(r, col_tier).value = tier

        providers.append(
            {
                "vendor": vendor,
                "tier": tier,
                "compat": compat,
                "endpoint": endpoint,
                "models": _split_models(models_raw),
                "signupUrl": signup,
                "pricingNotePer1M": price,
                "iconText": icon_text or vendor[:3],
                "iconColor": icon_color or "#2563EB",
            }
        )

    # rebuild Models sheet (optional)
    if "Models" in wb.sheetnames:
        ws2 = wb["Models"]
        ws2.delete_rows(1, ws2.max_row)
        ws2.append(["AI厂商", "梯队", "compat", "模型名称"])
        for p in providers:
            for m in p["models"]:
                ws2.append([p["vendor"], p["tier"], p["compat"], m])
        ws2.freeze_panes = "A2"
        _autofit(ws2)

    # make columns readable
    ws.freeze_panes = "A2"
    for c in [col_endpoint, col_models, col_signup, col_price]:
        for r in range(2, ws.max_row + 1):
            ws.cell(r, c).alignment = Alignment(wrap_text=True, vertical="top")
    _autofit(ws)

    out_dir.mkdir(parents=True, exist_ok=True)
    out_xlsx = out_dir / "providers_full_with_tier.xlsx"
    out_json = out_dir / "providers.json"

    wb.save(out_xlsx)
    out_json.write_text(
        json.dumps(
            {
                "version": datetime.now().strftime("%Y-%m"),
                "source": "从 providers_full.xlsx 自动生成（用于下拉预设/手工选择）",
                "providers": providers,
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    return out_xlsx, out_json


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--xlsx", required=True, help="providers_full.xlsx 路径")
    ap.add_argument("--out", required=True, help="输出目录（生成 providers.json 与 providers_full_with_tier.xlsx）")
    args = ap.parse_args()
    out_xlsx, out_json = convert(Path(args.xlsx), Path(args.out))
    print("Wrote:", out_xlsx)
    print("Wrote:", out_json)


if __name__ == "__main__":
    main()

