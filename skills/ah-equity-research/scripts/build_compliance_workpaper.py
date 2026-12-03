#!/usr/bin/env python3
"""Generate a Chinese sell-side securities research compliance workpaper (合规底稿.xlsx).

    python build_compliance_workpaper.py support/spec.json --out 合规底稿.xlsx
           [--sources support/sources.json] [--screenshot-rows 6]

Layout follows Chinese brokerage QC/compliance workpaper conventions:
- Sheet 1 (`正文与图表底稿`): Columns A–J matching standard brokerage layout:
    A: 报告位置（如 首页-要点1 / 第1章-第一段 / 图1 / 表1）
    B: 正文关键句 / 核验数据摘录
    C–H: 原始证据截图 / 摘录粘贴区（每个来源下方自动留出空行供粘贴截图）
    I: 资料来源名称（权威公开信源）
    J: 原始来源链接（可点击超链接）与定位
  When a paragraph cites multiple sources, the first source row carries the paragraph
  label in Col A, and subsequent source rows leave Col A blank while listing Col I & J
  with screenshot padding rows between them.
- Sheet 2 (`资料来源总表`): Full registry from sources.json with cutoff compliance check.
- Sheet 3 (`核心数据与估值核对`): Snapshot of model hash, valuation summary, and thresholds.
"""
from __future__ import annotations
import argparse, json, re
from pathlib import Path
from typing import Any

CN_NUM = ["一", "二", "三", "四", "五", "六", "七", "八", "九", "十",
          "十一", "十二", "十三", "十四", "十五", "十六", "十七", "十八", "十九", "二十"]


def _cn_para(idx: int) -> str:
    return f"第{CN_NUM[idx - 1]}段" if 1 <= idx <= len(CN_NUM) else f"第{idx}段"


def _load_json(path: Path | None) -> dict | None:
    if path is None or not path.is_file():
        return None
    return json.loads(path.read_text(encoding="utf-8-sig"))


def _match_sources_for_text(text: str, source_str: str, sources: list[dict], explicit_ids: list[str] | None = None) -> list[dict]:
    """Match a paragraph or exhibit to its supporting source records in sources.json."""
    by_id = {s.get("id"): s for s in sources if s.get("id")}
    if explicit_ids:
        hits = [by_id[i] for i in explicit_ids if i in by_id]
        if hits:
            return hits

    hay = f"{text} {source_str}"
    matched: list[dict] = []
    seen: set[str] = set()

    def _add(s: dict) -> None:
        sid = s.get("id") or s.get("label") or ""
        if sid not in seen:
            seen.add(sid)
            matched.append(s)

    # 1. Direct keyword / label / title / locator cues
    for s in sources:
        label = str(s.get("label", ""))
        title = str(s.get("title", ""))
        loc = str(s.get("locator", ""))
        kind = str(s.get("kind", ""))
        # Exact label or distinctive keywords
        cues = []
        if label:
            cues.append(label)
        # Extract year+report cues like 2025年报, 2026一季报, 2026三季报, 2026Q1, 2026Q3
        for m in re.findall(r"(20\d{2})\s*年?\s*(年报|年度报告|一季报|第一季度|半年报|中报|三季报|第三季度)", f"{label} {title}"):
            yr, per = m
            if "年" in per:
                cues += [f"{yr}年年报", f"{yr}年报", f"{yr}A", f"{yr}年全年", f"{yr}年末", f"{yr}年主营"]
            elif "一" in per:
                cues += [f"{yr}年一季报", f"{yr}一季报", f"{yr}Q1", f"{yr}年1–4月", f"{yr}年1-4月"]
            elif "半" in per or "中" in per:
                cues += [f"{yr}半年报", f"{yr}中报", f"{yr}H1"]
            elif "三" in per:
                cues += [f"{yr}年三季报", f"{yr}三季报", f"{yr}Q1–Q3", f"{yr}Q1-Q3", f"{yr}Q3"]
        if kind == "market_data" or "Tushare" in label or "Tushare" in title:
            cues += ["Tushare", "收盘价", "总市值", "可比", "寒武纪", "海光", "翱捷", "52周", "股价", "Beta", "WACC"]
        if kind == "sell_side" or "一致预期" in label or "一致预期" in title:
            cues += ["一致预期", "卖方"]
        if kind == "industry":
            # Pull Latin brand names or Chinese 2-4 char org names from title/label
            cues += re.findall(r"[A-Za-z]{4,}", f"{label} {title}")
        if any(c and c in hay for c in cues):
            _add(s)

    # 2. Fallback to source_str tokens (e.g. "公司公告，Tushare")
    if not matched and source_str:
        for s in sources:
            kind = str(s.get("kind", ""))
            if ("公司公告" in source_str or "年报" in source_str) and kind == "filing":
                _add(s)
            if "Tushare" in source_str and kind == "market_data":
                _add(s)
            if "一致预期" in source_str and kind == "sell_side":
                _add(s)

    return matched


def _extract_workpaper_entries(spec: dict, sources: list[dict]) -> list[dict]:
    """Walk cover and body blocks in reading order to build paragraph/exhibit workpaper entries."""
    entries: list[dict] = []
    thresholds = spec.get("thresholds") or {}

    def _sub_th(txt: str) -> str:
        return re.sub(r"\{th:([^}]+)\}", lambda m: str(thresholds.get(m.group(1), m.group(0))), txt or "")

    # Cover theses
    cover = spec.get("cover") or {}
    for idx, th in enumerate(cover.get("theses") or [], 1):
        txt = _sub_th(th.get("text", ""))
        lead = _sub_th(th.get("lead", "")) or txt[:80]
        srcs = _match_sources_for_text(txt, "", sources, th.get("source_ids"))
        entries.append({"loc": f"首页-要点{idx}", "excerpt": lead, "full_text": txt, "sources": srcs})

    if cover.get("forecast"):
        entries.append({
            "loc": "首页-盈利预测摘要表",
            "excerpt": "封面财务指标与估值倍数摘要（含历史实绩与三年预测）",
            "full_text": "封面盈利预测摘要",
            "sources": _match_sources_for_text("2025年报 Tushare 一致预期", "公司公告，Tushare", sources),
        })

    # Body chapters, paragraphs, figures, tables
    chap = 0
    para_in_chap = 0
    fig_idx = 0
    tbl_idx = 0
    in_app = False
    app_sec = 0

    for b in spec.get("body") or []:
        ty = b.get("type", "")
        if ty == "h1":
            if b.get("appendix"):
                in_app = True
            else:
                chap += 1
                para_in_chap = 0
        elif ty == "h2" and in_app:
            app_sec += 1
            para_in_chap = 0
        elif ty == "p":
            para_in_chap += 1
            txt = _sub_th(b.get("text", ""))
            lead = _sub_th(b.get("bold_lead", "")) or txt[:90]
            prefix = f"附录{app_sec}" if in_app else f"第{chap}章"
            loc = f"{prefix}-{_cn_para(para_in_chap)}"
            srcs = _match_sources_for_text(f"{lead} {txt}", b.get("source", ""), sources, b.get("source_ids"))
            entries.append({"loc": loc, "excerpt": lead, "full_text": txt, "sources": srcs})
        elif ty == "figure":
            fig_idx += 1
            cap = _sub_th(b.get("caption", f"图{fig_idx}"))
            srcs = _match_sources_for_text(cap, b.get("source", ""), sources, b.get("source_ids"))
            entries.append({"loc": f"图{fig_idx}", "excerpt": cap, "full_text": cap, "sources": srcs})
        elif ty in ("table", "model_table"):
            tbl_idx += 1
            cap = _sub_th(b.get("caption", f"表{tbl_idx}"))
            srcs = _match_sources_for_text(cap, b.get("source", ""), sources, b.get("source_ids"))
            entries.append({"loc": f"表{tbl_idx}", "excerpt": cap, "full_text": cap, "sources": srcs})
        elif ty == "valuation_summary":
            fig_idx += 1
            tbl_idx += 1
            srcs = _match_sources_for_text("Tushare 2025年报 一致预期", "公司公告，Tushare", sources)
            entries.append({"loc": f"图{fig_idx}/表{tbl_idx}", "excerpt": "估值足球场图、方法对照与目标价合理性检查", "full_text": "", "sources": srcs})
        elif ty in ("method_table", "comps_table"):
            tbl_idx += 1
            cap = "估值方法适用性评估" if ty == "method_table" else "可比公司估值筛选表"
            srcs = _match_sources_for_text("Tushare 可比", "Tushare", sources)
            entries.append({"loc": f"表{tbl_idx}", "excerpt": cap, "full_text": cap, "sources": srcs})

    return entries


def build_workpaper(spec_path: Path, out_path: Path, sources_path: Path | None = None,
                    screenshot_rows: int = 6) -> dict:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L

    base = spec_path.parent
    spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    src_file = sources_path or (base / spec["sources"] if spec.get("sources") else None)
    ledger = _load_json(src_file) or {"cutoff": spec.get("meta", {}).get("cutoff_date", ""), "sources": []}
    sources: list[dict] = ledger.get("sources") or []
    cutoff = ledger.get("cutoff") or spec.get("meta", {}).get("cutoff_date", "")

    entries = _extract_workpaper_entries(spec, sources)

    wb = Workbook()
    meta = spec.get("meta") or {}
    company = meta.get("company", "公司")
    ticker = meta.get("ticker", "")

    # Styles
    NAVY = PatternFill("solid", fgColor="13294B")
    HDR = PatternFill("solid", fgColor="D9E1F2")
    BAND = PatternFill("solid", fgColor="F5F7FA")
    WARN = PatternFill("solid", fgColor="FFF2CC")
    OK_FILL = PatternFill("solid", fgColor="E2EFDA")
    WHITE_BOLD = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    HDR_FONT = Font(name="微软雅黑", size=9.5, bold=True, color="13294B")
    BODY_FONT = Font(name="微软雅黑", size=9.5, color="1E2328")
    BOLD_FONT = Font(name="微软雅黑", size=9.5, bold=True, color="13294B")
    LINK_FONT = Font(name="微软雅黑", size=9, color="0563C1", underline="single")
    MUTED_FONT = Font(name="微软雅黑", size=8.5, italic=True, color="7A8590")
    THIN = Side(style="thin", color="D0D7DE")
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

    # ---------- Sheet 1: 正文与图表底稿 (Columns A–J matching brokerage template) ----------
    ws = wb.active
    ws.title = "正文与图表底稿"
    ws.merge_cells("A1:J1")
    ws["A1"] = f"{company}（{ticker}）研究报告合规底稿｜研究截止日：{cutoff}"
    ws["A1"].font = WHITE_BOLD
    ws["A1"].fill = NAVY
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    headers = [
        (1, "报告位置"),
        (2, "关键句 / 核心数据摘录"),
        (3, "原始证据截图 / 核验粘贴区（C–H列预留）"),
        (9, "资料来源"),
        (10, "来源链接 / 定位"),
    ]
    ws.merge_cells("C2:H2")
    for ci in range(1, 11):
        cell = ws.cell(2, ci)
        cell.fill = HDR
        cell.font = HDR_FONT
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for ci, text in headers:
        ws.cell(2, ci, text)
    ws.row_dimensions[2].height = 22

    # Column widths (C-H wide enough for pasting screenshots cleanly)
    widths = {1: 18, 2: 42, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 28, 10: 44}
    for ci, w in widths.items():
        ws.column_dimensions[L(ci)].width = w

    r = 3
    missing_source_entries = 0
    total_source_rows = 0
    for ent in entries:
        srcs = ent["sources"]
        if not srcs:
            missing_source_entries += 1
            srcs = [{"label": "【待补来源】", "url": "", "locator": "请补充公开信源与原始链接", "missing": True}]
        for s_idx, s in enumerate(srcs):
            total_source_rows += 1
            is_first = (s_idx == 0)
            c_loc = ws.cell(r, 1, ent["loc"] if is_first else "")
            c_exc = ws.cell(r, 2, ent["excerpt"] if is_first else "")
            c_loc.font = BOLD_FONT if is_first else BODY_FONT
            c_exc.font = BODY_FONT
            c_loc.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            c_exc.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

            ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
            c_pad = ws.cell(r, 3, f"核验定位：{s.get('locator', '')}" if s.get("locator") else "（在此下方粘贴原始截图）")
            c_pad.font = MUTED_FONT
            c_pad.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

            src_name = s.get("label") or s.get("title") or "【待补来源】"
            c_src = ws.cell(r, 9, src_name)
            c_src.font = BODY_FONT
            c_src.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

            url = str(s.get("url", "") or "").strip()
            c_url = ws.cell(r, 10, url if url else (s.get("locator", "") or ""))
            if url.startswith(("http://", "https://")):
                c_url.hyperlink = url
                c_url.font = LINK_FONT
            else:
                c_url.font = BODY_FONT
            c_url.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

            fill = WARN if s.get("missing") else (BAND if is_first else None)
            for ci in range(1, 11):
                cell = ws.cell(r, ci)
                cell.border = BORDER
                if fill:
                    cell.fill = fill
            ws.row_dimensions[r].height = 28 if is_first else 20
            r += 1

            # Reserve blank rows below each source for pasting evidence screenshots (matching brokerage format)
            for _ in range(max(screenshot_rows, 0)):
                ws.row_dimensions[r].height = 18
                r += 1

    ws.freeze_panes = "A3"

    # ---------- Sheet 2: 资料来源总表 ----------
    S2 = wb.create_sheet("资料来源总表")
    S2.merge_cells("A1:G1")
    S2["A1"] = f"{company}（{ticker}）公开资料来源总表（截止日：{cutoff}）"
    S2["A1"].font = WHITE_BOLD
    S2["A1"].fill = NAVY
    S2.row_dimensions[1].height = 24
    s2_hdr = ["来源ID", "资料来源名称", "来源类别", "发布日期", "截止日合规", "具体定位（页码/章节/接口）", "原始链接"]
    for ci, h in enumerate(s2_hdr, 1):
        c = S2.cell(2, ci, h)
        c.fill = HDR; c.font = HDR_FONT; c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    for ci, w in enumerate([10, 26, 14, 14, 14, 44, 42], 1):
        S2.column_dimensions[L(ci)].width = w

    cutoff_violations = 0
    for idx, s in enumerate(sources, 3):
        pub = str(s.get("published", "") or "")
        ok_date = (not cutoff) or (not pub) or (pub <= cutoff)
        if not ok_date:
            cutoff_violations += 1
        vals = [s.get("id", ""), s.get("label", ""), s.get("kind", ""), pub,
                "通过" if ok_date else "超期！", s.get("locator", ""), s.get("url", "")]
        for ci, v in enumerate(vals, 1):
            c = S2.cell(idx, ci, v)
            c.font = BODY_FONT; c.border = BORDER
            c.alignment = Alignment(horizontal="center" if ci in (1, 3, 4, 5) else "left", vertical="center", wrap_text=True)
            if ci == 5:
                c.fill = OK_FILL if ok_date else WARN
            if ci == 7 and isinstance(v, str) and v.startswith(("http://", "https://")):
                c.hyperlink = v
                c.font = LINK_FONT
        S2.row_dimensions[idx].height = 22
    S2.freeze_panes = "A3"

    # ---------- Sheet 3: 核心数据与估值核对 ----------
    S3 = wb.create_sheet("核心数据与估值核对")
    S3.merge_cells("A1:D1")
    S3["A1"] = f"{company}（{ticker}）核心估值、模型与阈值核对"
    S3["A1"].font = WHITE_BOLD; S3["A1"].fill = NAVY
    S3.row_dimensions[1].height = 24
    for ci, (h, w) in enumerate([("核对项", 28), ("取值 / 结论", 26), ("来源 / 依据", 34), ("备注", 32)], 1):
        c = S3.cell(2, ci, h)
        c.fill = HDR; c.font = HDR_FONT; c.border = BORDER
        S3.column_dimensions[L(ci)].width = w

    val_json = _load_json(base / spec["valuation"]) if spec.get("valuation") else None
    inv_json = _load_json(base / "mapped-inventory.json")
    rating = spec.get("rating") or {}
    audit_rows = [
        ("公司与证券代码", f"{company}（{ticker}）", "报告元数据", ""),
        ("研究截止日", cutoff, "合规红线", "所有引用信息发布日期不得晚于截止日"),
        ("股票评级 / 目标价", f"{rating.get('stock', '—')} / {rating.get('target_price', '—')}元", "评级体系", f"当前股价 {rating.get('price', '—')}元"),
        ("估值模型文件", meta.get("model", "—"), "S1模型盘点", f"SHA256: {(inv_json or {}).get('sha256', '—')[:16]}..."),
    ]
    if val_json and val_json.get("primary"):
        p = val_json["primary"]
        audit_rows.append(("主估值方法", p.get("label", p.get("method", "")), "valuation.json", f"模型原值 {p.get('model_value', '—')}元"))
        for cc in val_json.get("cross_checks") or []:
            audit_rows.append((f"交叉验证：{cc.get('method', '')}", f"{cc.get('low', '—')}–{cc.get('high', '—')}元", cc.get("basis", "")[:40], cc.get("role", "cross_check")))
    for tk, tv in (spec.get("thresholds") or {}).items():
        audit_rows.append((f"统一阈值：{tk}", str(tv), "spec.thresholds", "正文与风险表共用"))

    for idx, row_vals in enumerate(audit_rows, 3):
        for ci, v in enumerate(row_vals, 1):
            c = S3.cell(idx, ci, v)
            c.font = BOLD_FONT if ci == 1 else BODY_FONT
            c.border = BORDER
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        S3.row_dimensions[idx].height = 22
    S3.freeze_panes = "A3"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return {
        "workpaper": str(out_path),
        "entries": len(entries),
        "source_rows": total_source_rows,
        "missing_source_entries": missing_source_entries,
        "sources_registered": len(sources),
        "cutoff_violations": cutoff_violations,
    }


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("spec", type=Path, help="Path to support/spec.json")
    ap.add_argument("--out", type=Path, required=True, help="Output compliance workpaper .xlsx path")
    ap.add_argument("--sources", type=Path, help="Optional sources.json override")
    ap.add_argument("--screenshot-rows", type=int, default=6, help="Blank rows reserved per source for screenshots (default 6)")
    a = ap.parse_args(argv)
    res = build_workpaper(a.spec, a.out, sources_path=a.sources, screenshot_rows=a.screenshot_rows)
    print(json.dumps(res, ensure_ascii=False))
    return 1 if res["cutoff_violations"] > 0 else 0


if __name__ == "__main__":
    raise SystemExit(main())
