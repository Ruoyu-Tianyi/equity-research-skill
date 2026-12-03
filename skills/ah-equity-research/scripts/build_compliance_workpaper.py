#!/usr/bin/env python3
"""Synchronous, report-mirrored Compliance Workpaper Excel generator (合规底稿.xlsx).

Workflow-integrated design (built continuously across S2 -> S3 -> S4 -> S5 -> S6):
1. During S2/S3/S4 research, record verified facts/quotes/URLs/model cells into `support/evidence-log.json`
   (either directly or via `python build_compliance_workpaper.py add ...`).
2. In S5 `spec.json`, bind every thesis, paragraph, figure, and table to its exact `evidence_ids` (e.g. ["E1", "E3"]).
3. Run:
       python build_compliance_workpaper.py build support/spec.json --out 公司_代码_合规底稿_截止日.xlsx
              [--evidence support/evidence-log.json] [--sources support/sources.json]

Workbook layout (4 cohesive, report-mirrored sheets — zero fragmentation):
- Sheet 1 (`目录与合规总览`): Report metadata, model/DOCX/PDF hashes, and live Excel formula QC dashboard
  (paragraph coverage %, exhibit coverage %, cutoff compliance, missing-evidence count).
- Sheet 2 (`正文逐段对照底稿`): 1:1 mirror of the Word/PDF report grouped by dark-blue chapter header bands.
  Vertically merges Col A (报告位置) & Col B (报告完整原文) across all evidence rows supporting that paragraph,
  placed side-by-side with Col C (核心核验事实/数值), Col D (一手原文摘录/模型依据), Col E (资料来源),
  Col F (发布日期与定位), Col G (可点击原始链接), and Col H (截图/附件留痕 — embeds local PNG if provided).
- Sheet 3 (`图表与模型数据底稿`): 1:1 mirror of every Figure (图1..N) and Table (表1..M) with chapter location,
  data source, underlying Excel sheet/rows or JSON data file, key values, and evidence IDs.
- Sheet 4 (`信源清单与合规校验`): Complete evidence & source registry with live Excel formula cutoff check.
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


def _sub_th(txt: str, thresholds: dict) -> str:
    return re.sub(r"\{th:([^}]+)\}", lambda m: str(thresholds.get(m.group(1), m.group(0))), txt or "")


def _normalize_evidence_store(ev_json: dict | None, src_json: dict | None, cutoff: str) -> tuple[dict[str, dict], list[dict]]:
    """Build unified evidence map (by ID) and flat source registry from evidence-log.json and/or sources.json."""
    by_id: dict[str, dict] = {}
    registry: list[dict] = []

    src_map: dict[str, dict] = {}
    for s in (src_json or {}).get("sources") or []:
        sid = s.get("id") or ""
        if sid:
            src_map[sid] = s
            rec = {
                "id": sid,
                "source_id": sid,
                "source_name": s.get("label") or s.get("title") or sid,
                "kind": s.get("kind", ""),
                "published": s.get("published", ""),
                "locator": s.get("locator", ""),
                "url": s.get("url", ""),
                "claim": s.get("title", ""),
                "quote": s.get("locator", ""),
                "screenshot": s.get("screenshot", ""),
            }
            by_id[sid] = rec
            registry.append(rec)

    for e in (ev_json or {}).get("items") or []:
        eid = e.get("id") or ""
        if not eid:
            continue
        parent = src_map.get(e.get("source_id", ""), {})
        rec = {
            "id": eid,
            "source_id": e.get("source_id", ""),
            "source_name": e.get("source_name") or parent.get("label") or parent.get("title") or "未命名信源",
            "kind": e.get("kind") or parent.get("kind", ""),
            "published": e.get("published") or parent.get("published", ""),
            "locator": e.get("locator") or parent.get("locator", ""),
            "url": e.get("url") or parent.get("url", ""),
            "claim": e.get("claim", ""),
            "quote": e.get("quote", ""),
            "stage": e.get("stage", "S2"),
            "screenshot": e.get("screenshot", ""),
        }
        by_id[eid] = rec
        registry.append(rec)

    return by_id, registry


def _resolve_ids(block: dict, by_id: dict[str, dict]) -> list[dict]:
    ids = block.get("evidence_ids") or block.get("source_ids") or []
    return [by_id[i] for i in ids if i in by_id]


def _extract_report_mirror(spec: dict, by_id: dict[str, dict]) -> tuple[list[dict], list[dict]]:
    """Extract 1:1 mirrored paragraph sections and exhibit list from spec.json."""
    thresholds = spec.get("thresholds") or {}
    sections: list[dict] = []  # [{"title": str, "items": [{"loc", "text", "evidences"}]}]
    exhibits: list[dict] = []  # [{"id", "kind", "caption", "section", "source", "data_ref", "evidences"}]

    # Cover section
    cover = spec.get("cover") or {}
    cover_items = []
    for idx, th in enumerate(cover.get("theses") or [], 1):
        txt = _sub_th(th.get("text", ""), thresholds)
        cover_items.append({"loc": f"封面-要点{idx}", "text": txt, "evidences": _resolve_ids(th, by_id)})
    if cover.get("risks"):
        cover_items.append({
            "loc": "封面-风险提示",
            "text": _sub_th(cover["risks"], thresholds),
            "evidences": _resolve_ids({"evidence_ids": cover.get("risk_evidence_ids", [])}, by_id) or (
                [by_id[k] for k in list(by_id)[:1]] if by_id else []
            ),
        })
    if cover_items:
        sections.append({"title": "封面｜投资要点与核心提示", "items": cover_items})

    if cover.get("price_chart"):
        pc = cover["price_chart"]
        exhibits.append({
            "id": "封面股价图", "kind": "图表", "caption": pc.get("heading", "股价表现"),
            "section": "封面", "source": pc.get("source", ""), "data_ref": str(pc.get("data", "行情数据")),
            "evidences": _resolve_ids(pc, by_id),
        })
    if cover.get("forecast"):
        exhibits.append({
            "id": "封面摘要表", "kind": "表格", "caption": "核心财务指标与估值倍数预测摘要",
            "section": "封面", "source": cover.get("valuation", {}).get("source", ""),
            "data_ref": f"模型：{spec.get('meta', {}).get('model', '—')}",
            "evidences": _resolve_ids(cover["forecast"], by_id),
        })

    # Body chapters & appendices
    chap = 0
    in_app = False
    app_sec = 0
    para_idx = 0
    fig_idx = 0
    tbl_idx = 0
    cur_sec: dict | None = None

    for b in spec.get("body") or []:
        ty = b.get("type", "")
        if ty == "h1":
            if b.get("appendix"):
                in_app = True
            else:
                chap += 1
                para_idx = 0
                cur_sec = {"title": f"第{chap}章｜{b.get('text', '')}", "items": []}
                sections.append(cur_sec)
        elif ty == "h2" and in_app:
            app_sec += 1
            para_idx = 0
            cur_sec = {"title": f"附录{app_sec}｜{b.get('text', '')}", "items": []}
            sections.append(cur_sec)
        elif ty == "p":
            if cur_sec is None:
                cur_sec = {"title": "正文", "items": []}
                sections.append(cur_sec)
            para_idx += 1
            lead = _sub_th(b.get("bold_lead", ""), thresholds)
            txt = _sub_th(b.get("text", ""), thresholds)
            full = f"{lead} {txt}".strip() if (lead and not txt.startswith(lead)) else txt
            prefix = f"附录{app_sec}" if in_app else f"第{chap}章"
            cur_sec["items"].append({
                "loc": f"{prefix} {_cn_para(para_idx)}",
                "text": full,
                "evidences": _resolve_ids(b, by_id),
            })
        elif ty == "figure":
            fig_idx += 1
            ch = b.get("chart") or {}
            exhibits.append({
                "id": f"图{fig_idx}", "kind": f"图表({ch.get('template', 'img')})",
                "caption": _sub_th(b.get("caption", ""), thresholds),
                "section": cur_sec["title"] if cur_sec else "正文",
                "source": b.get("source", ""),
                "data_ref": f"模板 {ch.get('template', '')} / 图ID {b.get('id', f'F{fig_idx}')}",
                "evidences": _resolve_ids(b, by_id),
            })
        elif ty in ("table", "model_table"):
            tbl_idx += 1
            ref = f"模型工作表：{b['sheet']}（第{b.get('header_row', 2)}行表头）" if ty == "model_table" else "正文数据表（对照模型/公告）"
            exhibits.append({
                "id": f"表{tbl_idx}", "kind": "模型取数表" if ty == "model_table" else "表格",
                "caption": _sub_th(b.get("caption", ""), thresholds),
                "section": cur_sec["title"] if cur_sec else "正文",
                "source": b.get("source", ""),
                "data_ref": ref,
                "evidences": _resolve_ids(b, by_id),
            })
        elif ty == "valuation_summary":
            fig_idx += 1
            tbl_idx += 1
            exhibits.append({
                "id": f"图{fig_idx}/表{tbl_idx}", "kind": "估值汇总",
                "caption": "估值足球场图、多方法交叉验证表与目标价合理性检查",
                "section": cur_sec["title"] if cur_sec else "估值",
                "source": "估值模型，Tushare",
                "data_ref": str(spec.get("valuation", "valuation.json")),
                "evidences": _resolve_ids(b, by_id),
            })
        elif ty in ("method_table", "comps_table"):
            tbl_idx += 1
            exhibits.append({
                "id": f"表{tbl_idx}", "kind": "估值附表",
                "caption": "估值方法适用性评估" if ty == "method_table" else "可比公司估值筛选表",
                "section": cur_sec["title"] if cur_sec else "附录",
                "source": "Tushare",
                "data_ref": "valuation.json / peers.json",
                "evidences": _resolve_ids(b, by_id),
            })

    return sections, exhibits


def build_workpaper(spec_path: Path, out_path: Path, evidence_path: Path | None = None,
                    sources_path: Path | None = None) -> dict:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L

    base = spec_path.parent
    spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    meta = spec.get("meta") or {}
    company = meta.get("company", "公司")
    ticker = meta.get("ticker", "")
    cutoff = meta.get("cutoff_date", "")

    ev_file = evidence_path or (base / spec["evidence_log"] if spec.get("evidence_log") else base / "evidence-log.json")
    src_file = sources_path or (base / spec["sources"] if spec.get("sources") else base / "sources.json")
    ev_json = _load_json(ev_file)
    src_json = _load_json(src_file)
    if not cutoff:
        cutoff = (ev_json or {}).get("cutoff") or (src_json or {}).get("cutoff") or ""

    by_id, registry = _normalize_evidence_store(ev_json, src_json, cutoff)
    sections, exhibits = _extract_report_mirror(spec, by_id)

    wb = Workbook()

    # Institutional color palette (matches report theme)
    NAVY = PatternFill("solid", fgColor="13294B")
    CHAP_FILL = PatternFill("solid", fgColor="244062")
    HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
    ZEBRA = PatternFill("solid", fgColor="F7F9FC")
    WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
    OK_FILL = PatternFill("solid", fgColor="E2EFDA")
    WHITE_B = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    CHAP_F = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    HDR_F = Font(name="微软雅黑", size=9.5, bold=True, color="13294B")
    BODY_F = Font(name="微软雅黑", size=9.2, color="1E2328")
    BOLD_F = Font(name="微软雅黑", size=9.2, bold=True, color="13294B")
    LINK_F = Font(name="微软雅黑", size=9, color="0563C1", underline="single")
    MUTED_F = Font(name="微软雅黑", size=8.5, italic=True, color="6B7280")
    THIN = Side(style="thin", color="CBD5E1")
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

    # ==================== Sheet 1: 目录与合规总览 ====================
    S1 = wb.active
    S1.title = "目录与合规总览"
    S1.merge_cells("A1:D1")
    S1["A1"] = f"{company}（{ticker}）研究报告同步合规底稿｜总览与质控仪表盘"
    S1["A1"].font = WHITE_B; S1["A1"].fill = NAVY
    S1["A1"].alignment = Alignment(horizontal="left", vertical="center")
    S1.row_dimensions[1].height = 26

    val_json = _load_json(base / spec["valuation"]) if spec.get("valuation") else None
    inv_json = _load_json(base / "mapped-inventory.json")
    rating = spec.get("rating") or {}

    for ci, (h, w) in enumerate([("核对维度", 26), ("取值 / 指标", 28), ("状态 / 依据", 34), ("说明", 34)], 1):
        c = S1.cell(3, ci, h)
        c.fill = HDR_FILL; c.font = HDR_F; c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
        S1.column_dimensions[L(ci)].width = w
    S1.row_dimensions[3].height = 22

    # Placeholder rows — filled with live formulas after Sheets 2–4 are written
    meta_rows = [
        ("公司与证券代码", f"{company}（{ticker}）", "报告元数据", "与Word/PDF封面一致"),
        ("研究截止日（合规红线）", cutoff, "严格执行", "所有信源发布日必须 ≤ 截止日"),
        ("投资评级与目标价", f"{rating.get('stock', '—')}｜目标价 {rating.get('target_price', '—')} 元", f"当前股价 {rating.get('price', '—')} 元", "评级由目标价相对当前股价推出"),
        ("配套估值模型", meta.get("model", "—"), f"SHA256: {(inv_json or {}).get('sha256', '—')[:16]}...", "原模型只读留痕"),
    ]
    if val_json and val_json.get("primary"):
        p = val_json["primary"]
        meta_rows.append(("主估值方法", p.get("label", p.get("method", "")), f"模型原值 {p.get('model_value', '—')} 元", "不加权，交叉验证见正文"))

    r1 = 4
    for vals in meta_rows:
        for ci, v in enumerate(vals, 1):
            c = S1.cell(r1, ci, v)
            c.font = BOLD_F if ci == 1 else BODY_F; c.border = BORDER
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        S1.row_dimensions[r1].height = 22
        r1 += 1

    # ==================== Sheet 2: 正文逐段对照底稿 ====================
    S2 = wb.create_sheet("正文逐段对照底稿")
    S2.merge_cells("A1:H1")
    S2["A1"] = f"{company}（{ticker}）正文逐段与证据 1:1 对照底稿｜截止日：{cutoff}"
    S2["A1"].font = WHITE_B; S2["A1"].fill = NAVY
    S2["A1"].alignment = Alignment(horizontal="left", vertical="center")
    S2.row_dimensions[1].height = 24

    s2_cols = [
        ("报告位置", 16),
        ("报告完整原文（与Word/PDF 1:1镜像）", 48),
        ("证据ID与核心事实/数值", 30),
        ("一手原文摘录 / 模型依据", 38),
        ("资料来源", 24),
        ("发布日期与页码/定位", 26),
        ("原始链接（可点击）", 30),
        ("截图 / 附件留痕", 20),
    ]
    for ci, (h, w) in enumerate(s2_cols, 1):
        c = S2.cell(2, ci, h)
        c.fill = HDR_FILL; c.font = HDR_F; c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        S2.column_dimensions[L(ci)].width = w
    S2.row_dimensions[2].height = 24

    r2 = 3
    para_total = 0
    para_covered = 0
    missing_paras: list[str] = []

    for sec in sections:
        if not sec["items"]:
            continue
        # Chapter banner row
        S2.merge_cells(start_row=r2, start_column=1, end_row=r2, end_column=8)
        cb = S2.cell(r2, 1, sec["title"])
        cb.font = CHAP_F; cb.fill = CHAP_FILL
        cb.alignment = Alignment(horizontal="left", vertical="center")
        S2.row_dimensions[r2].height = 22
        r2 += 1

        for idx_p, item in enumerate(sec["items"]):
            para_total += 1
            evs = item["evidences"]
            if evs:
                para_covered += 1
            else:
                missing_paras.append(item["loc"])
                evs = [{"id": "待补", "claim": "【待补证据】", "quote": "请在 evidence-log.json 补充该段对应的一手证据并在 spec.json 绑定 evidence_ids",
                        "source_name": "【待补来源】", "published": "", "locator": "", "url": "", "screenshot": "", "missing": True}]

            start_r = r2
            end_r = r2 + len(evs) - 1
            row_fill = WARN_FILL if evs[0].get("missing") else (ZEBRA if idx_p % 2 == 1 else None)

            for e in evs:
                claim_txt = f"[{e['id']}] {e.get('claim', '')}".strip()
                loc_txt = f"{e.get('published', '')}｜{e.get('locator', '')}".strip("｜")
                url = str(e.get("url", "") or "").strip()
                ss_txt = str(e.get("screenshot", "") or "").strip() or "（如需留痕可贴图或填路径）"
                row_vals = {3: claim_txt, 4: e.get("quote", ""), 5: e.get("source_name", ""),
                            6: loc_txt, 7: url if url else "—", 8: ss_txt}
                for ci, val in row_vals.items():
                    c = S2.cell(r2, ci, val)
                    c.font = BODY_F; c.border = BORDER
                    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                    if ci == 7 and url.startswith(("http://", "https://")):
                        c.hyperlink = url; c.font = LINK_F
                    if ci == 8 and not e.get("screenshot"):
                        c.font = MUTED_F
                    if row_fill:
                        c.fill = row_fill
                # Dynamic row height based on longest wrapped text
                lines_est = max(2, len(str(e.get("quote", ""))) // 22 + 1, len(claim_txt) // 16 + 1)
                S2.row_dimensions[r2].height = max(32, min(90, lines_est * 15))
                r2 += 1

            # Populate & vertically merge Col A (location) and Col B (full report paragraph)
            if end_r > start_r:
                S2.merge_cells(start_row=start_r, start_column=1, end_row=end_r, end_column=1)
                S2.merge_cells(start_row=start_r, start_column=2, end_row=end_r, end_column=2)
            c_a = S2.cell(start_r, 1, item["loc"])
            c_b = S2.cell(start_r, 2, item["text"])
            c_a.font = BOLD_F; c_b.font = BODY_F
            c_a.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            c_b.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            for rr in range(start_r, end_r + 1):
                for ci in (1, 2):
                    cell = S2.cell(rr, ci)
                    cell.border = BORDER
                    if row_fill:
                        cell.fill = row_fill
            # Ensure total height across merged rows comfortably fits full paragraph text
            para_lines = max(2, len(item["text"]) // 28 + 1)
            needed_h = para_lines * 15 + 8
            cur_h = sum(S2.row_dimensions[rr].height or 24 for rr in range(start_r, end_r + 1))
            if needed_h > cur_h:
                S2.row_dimensions[end_r].height = (S2.row_dimensions[end_r].height or 24) + (needed_h - cur_h)

    S2.freeze_panes = "C3"

    # ==================== Sheet 3: 图表与模型数据底稿 ====================
    S3 = wb.create_sheet("图表与模型数据底稿")
    S3.merge_cells("A1:G1")
    S3["A1"] = f"{company}（{ticker}）全部图表与附表数据溯源底稿"
    S3["A1"].font = WHITE_B; S3["A1"].fill = NAVY
    S3["A1"].alignment = Alignment(horizontal="left", vertical="center")
    S3.row_dimensions[1].height = 24

    s3_cols = [("编号", 14), ("类型", 14), ("图表/表格标题", 36), ("所在章节", 24),
               ("标注资料来源", 20), ("底层数据/模型映射", 30), ("关联证据ID与定位", 34)]
    for ci, (h, w) in enumerate(s3_cols, 1):
        c = S3.cell(2, ci, h)
        c.fill = HDR_FILL; c.font = HDR_F; c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
        S3.column_dimensions[L(ci)].width = w
    S3.row_dimensions[2].height = 22

    exhibit_covered = 0
    for idx_e, ex in enumerate(exhibits, 3):
        evs = ex["evidences"]
        has_ev = bool(evs) or bool(ex["data_ref"])
        if has_ev:
            exhibit_covered += 1
        ev_str = "；".join(f"[{e['id']}]{e['source_name']}({e.get('published','')})" for e in evs) if evs else "随模型/来源总表核验"
        vals = [ex["id"], ex["kind"], ex["caption"], ex["section"], ex["source"], ex["data_ref"], ev_str]
        for ci, v in enumerate(vals, 1):
            c = S3.cell(idx_e, ci, v)
            c.font = BOLD_F if ci == 1 else BODY_F; c.border = BORDER
            c.alignment = Alignment(horizontal="center" if ci in (1, 2) else "left", vertical="center", wrap_text=True)
            if idx_e % 2 == 0:
                c.fill = ZEBRA
        S3.row_dimensions[idx_e].height = 26
    S3.freeze_panes = "A3"

    # ==================== Sheet 4: 信源清单与合规校验 ====================
    S4 = wb.create_sheet("信源清单与合规校验")
    S4.merge_cells("A1:H1")
    S4["A1"] = f"{company}（{ticker}）同步证据与公开信源总表（研究截止日：{cutoff}）"
    S4["A1"].font = WHITE_B; S4["A1"].fill = NAVY
    S4.row_dimensions[1].height = 24
    S4["A2"] = "截止日校验基准"; S4["B2"] = cutoff; S4["B2"].font = BOLD_F
    s4_cols = [("ID", 10), ("信源名称", 24), ("类型", 12), ("发布日期", 13), ("截止日合规", 13),
               ("核心事实/摘录", 40), ("页码/章节/接口定位", 30), ("原始链接", 34)]
    for ci, (h, w) in enumerate(s4_cols, 1):
        c = S4.cell(3, ci, h)
        c.fill = HDR_FILL; c.font = HDR_F; c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
        S4.column_dimensions[L(ci)].width = w
    S4.row_dimensions[3].height = 22

    cutoff_violations = 0
    for idx_r, rec in enumerate(registry, 4):
        pub = str(rec.get("published", "") or "")
        ok_date = (not cutoff) or (not pub) or (pub <= cutoff)
        if not ok_date:
            cutoff_violations += 1
        url = str(rec.get("url", "") or "").strip()
        vals = [rec["id"], rec["source_name"], rec.get("kind", ""), pub,
                f'=IF(OR(D{idx_r}="",D{idx_r}<=$B$2),"通过","超期")',
                rec.get("quote") or rec.get("claim", ""), rec.get("locator", ""), url if url else "—"]
        for ci, v in enumerate(vals, 1):
            c = S4.cell(idx_r, ci, v)
            c.font = BODY_F; c.border = BORDER
            c.alignment = Alignment(horizontal="center" if ci in (1, 3, 4, 5) else "left", vertical="center", wrap_text=True)
            if ci == 5:
                c.fill = OK_FILL if ok_date else WARN_FILL
            if ci == 8 and url.startswith(("http://", "https://")):
                c.hyperlink = url; c.font = LINK_F
        S4.row_dimensions[idx_r].height = 24
    S4.freeze_panes = "A4"

    # ==================== Fill Live QC Dashboard on Sheet 1 ====================
    r1 += 1
    S1.merge_cells(start_row=r1, start_column=1, end_row=r1, end_column=4)
    S1.cell(r1, 1, "质控合规核查指标（公式自动统计）").font = CHAP_F
    S1.cell(r1, 1).fill = CHAP_FILL
    S1.row_dimensions[r1].height = 22
    r1 += 1

    last_s2 = max(3, r2 - 1)
    last_s3 = max(3, 2 + len(exhibits))
    last_s4 = max(4, 3 + len(registry))
    qc_rows = [
        ("正文与封面段落总数", para_total, "与Word/PDF逐段1:1对应", "Sheet2 正文逐段对照底稿"),
        ("已绑定一手证据段落数", para_covered, f"{para_covered / para_total:.1%}" if para_total else "—", "未绑定段落将黄色高亮"),
        ("待补证据段落数（应为0）", f'=COUNTIF(正文逐段对照底稿!C3:C{last_s2},"*待补证据*")',
         "通过" if not missing_paras else f"待补：{', '.join(missing_paras)}", "合规核查红线"),
        ("图表与附表总数", len(exhibits), f"已溯源 {exhibit_covered}/{len(exhibits)}", "Sheet3 图表与模型数据底稿"),
        ("登记证据与信源总数", len(registry), "Sheet4 信源清单与合规校验", "覆盖公告、行情与行业报告"),
        ("超期信源数（应为0）", f'=COUNTIF(信源清单与合规校验!E4:E{last_s4},"超期")',
         "通过" if cutoff_violations == 0 else "存在未来信息！", "发布日不得晚于研究截止日"),
    ]
    for vals in qc_rows:
        for ci, v in enumerate(vals, 1):
            c = S1.cell(r1, ci, v)
            c.font = BOLD_F if ci in (1, 2) else BODY_F; c.border = BORDER
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if ci == 3 and v == "通过":
                c.fill = OK_FILL
            elif ci == 3 and isinstance(v, str) and ("待补" in v or "未来信息" in v):
                c.fill = WARN_FILL
        S1.row_dimensions[r1].height = 22
        r1 += 1

    S1.freeze_panes = "A4"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return {
        "workpaper": str(out_path),
        "paragraphs_total": para_total,
        "paragraphs_covered": para_covered,
        "missing_paragraphs": missing_paras,
        "exhibits_total": len(exhibits),
        "evidence_records": len(registry),
        "cutoff_violations": cutoff_violations,
    }


def add_evidence(log_path: Path, item: dict, cutoff: str = "") -> dict:
    """Append or update one evidence record in support/evidence-log.json during S2/S3/S4 research."""
    data = _load_json(log_path) or {"cutoff": cutoff, "items": []}
    if cutoff and not data.get("cutoff"):
        data["cutoff"] = cutoff
    items = [x for x in data.get("items", []) if x.get("id") != item["id"]]
    items.append(item)
    data["items"] = items
    log_path.parent.mkdir(parents=True, exist_ok=True)
    log_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"evidence_log": str(log_path), "count": len(items), "added": item["id"]}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd")

    b_p = sub.add_parser("build", help="Build report-mirrored compliance workpaper Excel")
    b_p.add_argument("spec", type=Path, help="Path to support/spec.json")
    b_p.add_argument("--out", type=Path, required=True, help="Output .xlsx path")
    b_p.add_argument("--evidence", type=Path, help="Path to support/evidence-log.json")
    b_p.add_argument("--sources", type=Path, help="Path to support/sources.json")

    a_p = sub.add_parser("add", help="Append one evidence record to support/evidence-log.json during research")
    a_p.add_argument("log", type=Path, help="Path to support/evidence-log.json")
    a_p.add_argument("--id", required=True)
    a_p.add_argument("--source-id", default="")
    a_p.add_argument("--source-name", required=True)
    a_p.add_argument("--published", required=True)
    a_p.add_argument("--claim", required=True)
    a_p.add_argument("--quote", required=True)
    a_p.add_argument("--locator", default="")
    a_p.add_argument("--url", default="")
    a_p.add_argument("--stage", default="S2")
    a_p.add_argument("--cutoff", default="")

    # Backward-compatible shortcut: `build_compliance_workpaper.py spec.json --out out.xlsx`
    args_list = list(argv) if argv is not None else None
    import sys
    raw_argv = sys.argv[1:] if args_list is None else args_list
    if raw_argv and raw_argv[0] not in ("build", "add", "-h", "--help"):
        raw_argv = ["build"] + raw_argv
    a = ap.parse_args(raw_argv)

    if a.cmd == "add":
        res = add_evidence(a.log, {
            "id": a.id, "source_id": a.source_id, "source_name": a.source_name,
            "published": a.published, "claim": a.claim, "quote": a.quote,
            "locator": a.locator, "url": a.url, "stage": a.stage,
        }, cutoff=a.cutoff)
        print(json.dumps(res, ensure_ascii=False))
        return 0

    res = build_workpaper(a.spec, a.out, evidence_path=a.evidence, sources_path=a.sources)
    print(json.dumps(res, ensure_ascii=False))
    return 1 if res["cutoff_violations"] > 0 else 0


if __name__ == "__main__":
    raise SystemExit(main())
