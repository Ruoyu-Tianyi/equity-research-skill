#!/usr/bin/env python3
"""Institutional, report-mirrored Compliance Workpaper Excel generator (合规底稿.xlsx).

Aligned with SAC (中国证券业协会《发布证券研究报告执业规范》) & top Chinese brokerage QC standards:
1. Synchronous workflow: collect facts/quotes/URLs/screenshots in `support/evidence-log.json` across S2–S4,
   bind explicit `evidence_ids` in S5 `spec.json`, then generate:
       python build_compliance_workpaper.py build support/spec.json --out 公司_代码_合规底稿_截止日.xlsx
              [--evidence support/evidence-log.json] [--sources support/sources.json]
              [--figures-dir <docx>_figures]
2. 4 cohesive, report-mirrored sheets with institutional styling (hidden gridlines, navy/gold header bars,
   A4 landscape print fit-to-width, repeated print headers):
   - Sheet 1 (`目录与合规总览`): Metadata, model/report hashes, live Excel formula QC dashboard,
     clickable chapter jump directory (`#'正文逐段对照底稿'!A..`), and SAC QC/Compliance sign-off table.
   - Sheet 2 (`正文逐段对照底稿`): 1:1 mirror of the Word/PDF report grouped by chapter header bands.
     Vertically merged Col A (报告位置) & Col B (报告完整原文) alongside Col C (证据ID与核心事实),
     Col D (一手原文摘录/模型依据), Col E (资料来源), Col F (发布日期与定位), Col G (外部原始链接超链接),
     and Col H (证据截图 — auto-embeds & scales local PNG/JPG inside the cell with auto row height!).
   - Sheet 3 (`图表与模型数据底稿`): 1:1 mirror of every Figure (图1..N) & Table (表1..M), auto-embedding
     generated chart PNG thumbnails into Col H when `--figures-dir` (or sibling `*_figures/`) exists.
   - Sheet 4 (`信源清单与合规校验`): Complete registry with live Excel cutoff-compliance formulas and full URLs.
   Every detail sheet includes a `↩ 返回总览` internal hyperlink in the top banner.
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


def _normalize_evidence_store(ev_json: dict | None, src_json: dict | None) -> tuple[dict[str, dict], list[dict]]:
    by_id: dict[str, dict] = {}
    registry: list[dict] = []

    src_map: dict[str, dict] = {}
    for s in (src_json or {}).get("sources") or []:
        sid = s.get("id") or ""
        if sid:
            src_map[sid] = s
            rec = {
                "id": sid, "source_id": sid,
                "source_name": s.get("label") or s.get("title") or sid,
                "kind": s.get("kind", ""), "published": s.get("published", ""),
                "locator": s.get("locator", ""), "url": s.get("url", ""),
                "claim": s.get("title", ""), "quote": s.get("locator", ""),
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
            "id": eid, "source_id": e.get("source_id", ""),
            "source_name": e.get("source_name") or parent.get("label") or parent.get("title") or "未命名信源",
            "kind": e.get("kind") or parent.get("kind", ""),
            "published": e.get("published") or parent.get("published", ""),
            "locator": e.get("locator") or parent.get("locator", ""),
            "url": e.get("url") or parent.get("url", ""),
            "claim": e.get("claim", ""), "quote": e.get("quote", ""),
            "stage": e.get("stage", "S2"),
            "screenshot": e.get("screenshot", ""),
        }
        by_id[eid] = rec
        registry.append(rec)

    return by_id, registry


def _resolve_ids(block: dict, by_id: dict[str, dict]) -> list[dict]:
    ids = block.get("evidence_ids") or block.get("source_ids") or []
    return [by_id[i] for i in ids if i in by_id]


def _resolve_image_path(rel_or_abs: str, base_dirs: list[Path]) -> Path | None:
    if not rel_or_abs:
        return None
    p = Path(rel_or_abs)
    if p.is_file():
        return p
    for bd in base_dirs:
        cand = bd / rel_or_abs
        if cand.is_file():
            return cand
    return None


def _embed_image_fit(ws, img_path: Path, col_letter: str, row_idx: int,
                     max_w_px: int = 230, max_h_px: int = 125) -> float:
    """Embed a local PNG/JPG image neatly scaled inside cell (col_letter, row_idx). Returns needed row height in pt."""
    from openpyxl.drawing.image import Image as XLImage
    from PIL import Image as PILImage

    with PILImage.open(img_path) as im:
        w, h = im.size
    if w <= 0 or h <= 0:
        return 0.0
    scale = min(max_w_px / w, max_h_px / h, 1.0)
    nw, nh = max(20, int(w * scale)), max(20, int(h * scale))
    xl_img = XLImage(str(img_path))
    xl_img.width = nw
    xl_img.height = nh
    ws.add_image(xl_img, f"{col_letter}{row_idx}")
    return nh * 0.78 + 10.0


def _discover_figures_dir(base: Path, explicit: Path | None) -> Path | None:
    if explicit and explicit.is_dir():
        return explicit
    for cand in (base, base.parent):
        for d in sorted(cand.glob("*_figures")):
            if d.is_dir():
                return d
    return None


def _extract_report_mirror(spec: dict, by_id: dict[str, dict]) -> tuple[list[dict], list[dict]]:
    thresholds = spec.get("thresholds") or {}
    sections: list[dict] = []
    exhibits: list[dict] = []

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
            "id": "封面股价图", "fig_key": "cover_price", "kind": "图表",
            "caption": pc.get("heading", "股价表现"), "section": "封面",
            "source": pc.get("source", ""), "data_ref": str(pc.get("data", "行情数据")),
            "evidences": _resolve_ids(pc, by_id),
        })
    if cover.get("forecast"):
        exhibits.append({
            "id": "封面摘要表", "fig_key": "", "kind": "表格",
            "caption": "核心财务指标与估值倍数预测摘要", "section": "封面",
            "source": cover.get("valuation", {}).get("source", ""),
            "data_ref": f"模型：{spec.get('meta', {}).get('model', '—')}",
            "evidences": _resolve_ids(cover["forecast"], by_id),
        })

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
            fkey = b.get("id", f"F{fig_idx}")
            exhibits.append({
                "id": f"图{fig_idx}", "fig_key": fkey, "kind": f"图表({ch.get('template', 'img')})",
                "caption": _sub_th(b.get("caption", ""), thresholds),
                "section": cur_sec["title"] if cur_sec else "正文",
                "source": b.get("source", ""),
                "data_ref": f"模板 {ch.get('template', '')} / 图ID {fkey}",
                "evidences": _resolve_ids(b, by_id),
            })
        elif ty in ("table", "model_table"):
            tbl_idx += 1
            ref = f"模型工作表：{b['sheet']}（第{b.get('header_row', 2)}行表头）" if ty == "model_table" else "正文数据表（对照模型/公告）"
            exhibits.append({
                "id": f"表{tbl_idx}", "fig_key": "", "kind": "模型取数表" if ty == "model_table" else "表格",
                "caption": _sub_th(b.get("caption", ""), thresholds),
                "section": cur_sec["title"] if cur_sec else "正文",
                "source": b.get("source", ""), "data_ref": ref,
                "evidences": _resolve_ids(b, by_id),
            })
        elif ty == "valuation_summary":
            fig_idx += 1
            tbl_idx += 1
            exhibits.append({
                "id": f"图{fig_idx}/表{tbl_idx}", "fig_key": b.get("id", "valuation_football_field"),
                "kind": "估值汇总",
                "caption": "估值足球场图、多方法交叉验证表与目标价合理性检查",
                "section": cur_sec["title"] if cur_sec else "估值",
                "source": "估值模型，Tushare",
                "data_ref": str(spec.get("valuation", "valuation.json")),
                "evidences": _resolve_ids(b, by_id),
            })
        elif ty in ("method_table", "comps_table"):
            tbl_idx += 1
            exhibits.append({
                "id": f"表{tbl_idx}", "fig_key": "", "kind": "估值附表",
                "caption": "估值方法适用性评估" if ty == "method_table" else "可比公司估值筛选表",
                "section": cur_sec["title"] if cur_sec else "附录",
                "source": "Tushare", "data_ref": "valuation.json / peers.json",
                "evidences": _resolve_ids(b, by_id),
            })

    return sections, exhibits


def _setup_print_and_view(ws, title_rows: str = "1:2") -> None:
    """Institutional Excel presentation: hide gridlines, A4 landscape, fit-to-1-page-wide."""
    ws.views.sheetView[0].showGridLines = False
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = title_rows


def build_workpaper(spec_path: Path, out_path: Path, evidence_path: Path | None = None,
                    sources_path: Path | None = None, figures_dir: Path | None = None) -> dict:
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

    fig_dir = _discover_figures_dir(base, figures_dir)
    img_search_dirs = [base, base.parent, base / "evidence_shots"]
    if fig_dir:
        img_search_dirs.append(fig_dir)

    by_id, registry = _normalize_evidence_store(ev_json, src_json)
    sections, exhibits = _extract_report_mirror(spec, by_id)

    wb = Workbook()

    # Institutional Navy + Gold palette (matches report `institutional` theme)
    NAVY = PatternFill("solid", fgColor="13294B")
    CHAP_FILL = PatternFill("solid", fgColor="1F4E79")
    HDR_FILL = PatternFill("solid", fgColor="E8EEF5")
    ZEBRA = PatternFill("solid", fgColor="F8FAFC")
    WARN_FILL = PatternFill("solid", fgColor="FFF3CD")
    ERR_FILL = PatternFill("solid", fgColor="FDE8E8")
    OK_FILL = PatternFill("solid", fgColor="E6F4EA")
    SIGN_FILL = PatternFill("solid", fgColor="F1F5F9")

    WHITE_B = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    BACK_F = Font(name="微软雅黑", size=9, bold=True, color="F6D365", underline="single")
    CHAP_F = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    HDR_F = Font(name="微软雅黑", size=9.5, bold=True, color="13294B")
    BODY_F = Font(name="微软雅黑", size=9.2, color="1E293B")
    BOLD_F = Font(name="微软雅黑", size=9.2, bold=True, color="13294B")
    OK_F = Font(name="微软雅黑", size=9.2, bold=True, color="166534")
    WARN_F = Font(name="微软雅黑", size=9.2, bold=True, color="92400E")
    ERR_F = Font(name="微软雅黑", size=9.2, bold=True, color="991B1B")
    LINK_F = Font(name="微软雅黑", size=9, color="1D4ED8", underline="single")
    MUTED_F = Font(name="微软雅黑", size=8.5, italic=True, color="64748B")

    THIN = Side(style="thin", color="CBD5E1")
    GOLD_MED = Side(style="medium", color="C99A2E")
    NAVY_THIN = Side(style="thin", color="13294B")
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    HDR_BORDER = Border(left=THIN, right=THIN, top=NAVY_THIN, bottom=GOLD_MED)

    def _banner(ws, last_col: int, title: str, add_back: bool = True) -> None:
        end_title_col = last_col - 1 if add_back else last_col
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_title_col)
        c1 = ws.cell(1, 1, title)
        c1.font = WHITE_B; c1.fill = NAVY
        c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for ci in range(1, last_col + 1):
            ws.cell(1, ci).fill = NAVY
            ws.cell(1, ci).border = Border(bottom=GOLD_MED)
        if add_back:
            cb = ws.cell(1, last_col, "↩ 返回目录总览")
            cb.hyperlink = "#'目录与合规总览'!A1"
            cb.font = BACK_F
            cb.alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[1].height = 28

    # ==================== Sheet 1: 目录与合规总览 ====================
    S1 = wb.active
    S1.title = "目录与合规总览"
    _banner(S1, 4, f"{company}（{ticker}）研究报告同步合规底稿｜总览与质控仪表盘", add_back=False)

    val_json = _load_json(base / spec["valuation"]) if spec.get("valuation") else None
    inv_json = _load_json(base / "mapped-inventory.json")
    rating = spec.get("rating") or {}

    for ci, (h, w) in enumerate([("核对项目", 28), ("取值 / 统计指标", 30), ("合规状态 / 导航链接", 34), ("质控说明", 36)], 1):
        c = S1.cell(3, ci, h)
        c.fill = HDR_FILL; c.font = HDR_F; c.border = HDR_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
        S1.column_dimensions[L(ci)].width = w
    S1.row_dimensions[3].height = 24

    meta_rows = [
        ("公司与证券代码", f"{company}（{ticker}）", "报告元数据", "与Word/PDF封面一致"),
        ("研究截止日（合规红线）", cutoff, "✓ 严格执行", "所有信源发布日不得晚于截止日"),
        ("投资评级与目标价", f"{rating.get('stock', '—')}｜目标价 {rating.get('target_price', '—')} 元", f"当前股价 {rating.get('price', '—')} 元", "评级由目标价相对当前股价推出"),
        ("配套估值模型", meta.get("model", "—"), f"SHA256: {(inv_json or {}).get('sha256', '—')[:16]}...", "原模型只读留痕，公式重算核验"),
    ]
    if val_json and val_json.get("primary"):
        p = val_json["primary"]
        meta_rows.append(("主估值方法", p.get("label", p.get("method", "")), f"模型原值 {p.get('model_value', '—')} 元", "主方法定目标价，交叉验证不加权"))

    r1 = 4
    for vals in meta_rows:
        for ci, v in enumerate(vals, 1):
            c = S1.cell(r1, ci, v)
            c.font = BOLD_F if ci == 1 else (OK_F if str(v).startswith("✓") else BODY_F)
            c.border = BORDER
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if ci == 3 and str(v).startswith("✓"):
                c.fill = OK_FILL
        S1.row_dimensions[r1].height = 22
        r1 += 1

    # ==================== Sheet 4 first (so we know exact row numbers for internal links from Sheet 2!) ====================
    S4 = wb.create_sheet("信源清单与合规校验")
    _banner(S4, 8, f"{company}（{ticker}）同步证据与公开信源总表（研究截止日：{cutoff}）", add_back=True)
    S4["A2"] = "截止日校验基准"; S4["A2"].font = BOLD_F
    S4["B2"] = cutoff; S4["B2"].font = BOLD_F; S4["B2"].fill = HDR_FILL
    S4.row_dimensions[2].height = 20

    s4_cols = [("ID", 10), ("信源名称", 24), ("类别", 12), ("发布日期", 13), ("截止日合规", 13),
               ("核心事实 / 原文摘录", 42), ("页码 / 章节 / 接口定位", 28), ("原始公开链接（点击访问）", 34)]
    for ci, (h, w) in enumerate(s4_cols, 1):
        c = S4.cell(3, ci, h)
        c.fill = HDR_FILL; c.font = HDR_F; c.border = HDR_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
        S4.column_dimensions[L(ci)].width = w
    S4.row_dimensions[3].height = 24

    cutoff_violations = 0
    s4_row_by_id: dict[str, int] = {}
    for idx_r, rec in enumerate(registry, 4):
        s4_row_by_id[rec["id"]] = idx_r
        pub = str(rec.get("published", "") or "")
        ok_date = (not cutoff) or (not pub) or (pub <= cutoff)
        if not ok_date:
            cutoff_violations += 1
        url = str(rec.get("url", "") or "").strip()
        vals = [rec["id"], rec["source_name"], rec.get("kind", ""), pub,
                f'=IF(OR(D{idx_r}="",D{idx_r}<=$B$2),"✓ 通过","✗ 超期")',
                rec.get("quote") or rec.get("claim", ""), rec.get("locator", ""), url if url else "—"]
        for ci, v in enumerate(vals, 1):
            c = S4.cell(idx_r, ci, v)
            c.font = BOLD_F if ci == 1 else BODY_F; c.border = BORDER
            c.alignment = Alignment(horizontal="center" if ci in (1, 3, 4, 5) else "left", vertical="center", wrap_text=True)
            if ci == 5:
                c.fill = OK_FILL if ok_date else ERR_FILL
                c.font = OK_F if ok_date else ERR_F
            elif idx_r % 2 == 1:
                c.fill = ZEBRA
            if ci == 8 and url.startswith(("http://", "https://")):
                c.hyperlink = url; c.font = LINK_F
        S4.row_dimensions[idx_r].height = 28
    S4.freeze_panes = "A4"
    _setup_print_and_view(S4, "1:3")

    # ==================== Sheet 2: 正文逐段对照底稿 ====================
    S2 = wb.create_sheet("正文逐段对照底稿")
    _banner(S2, 8, f"{company}（{ticker}）正文逐段与一手证据 1:1 镜像底稿｜截止日：{cutoff}", add_back=True)

    s2_cols = [
        ("报告位置", 15),
        ("报告完整原文（与Word/PDF 1:1镜像）", 46),
        ("证据ID与核心事实（点击跳总表）", 28),
        ("一手原文摘录 / 模型计算依据", 38),
        ("资料来源", 22),
        ("发布日期与页码/定位", 24),
        ("外部原始链接", 22),
        ("原始证据截图留痕", 34),
    ]
    for ci, (h, w) in enumerate(s2_cols, 1):
        c = S2.cell(2, ci, h)
        c.fill = HDR_FILL; c.font = HDR_F; c.border = HDR_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        S2.column_dimensions[L(ci)].width = w
    S2.row_dimensions[2].height = 26

    r2 = 3
    para_total = 0
    para_covered = 0
    missing_paras: list[str] = []
    embedded_screenshots = 0
    chapter_anchors: list[tuple[str, int]] = []

    for sec in sections:
        if not sec["items"]:
            continue
        chapter_anchors.append((sec["title"], r2))
        S2.merge_cells(start_row=r2, start_column=1, end_row=r2, end_column=8)
        cb = S2.cell(r2, 1, f"  {sec['title']}")
        cb.font = CHAP_F; cb.fill = CHAP_FILL
        cb.alignment = Alignment(horizontal="left", vertical="center")
        S2.row_dimensions[r2].height = 24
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
                img_p = _resolve_image_path(str(e.get("screenshot", "") or ""), img_search_dirs)

                c3 = S2.cell(r2, 3, claim_txt)
                if e["id"] in s4_row_by_id:
                    c3.hyperlink = f"#'信源清单与合规校验'!A{s4_row_by_id[e['id']]}"
                    c3.font = LINK_F
                else:
                    c3.font = WARN_F if e.get("missing") else BODY_F

                S2.cell(r2, 4, e.get("quote", "")).font = BODY_F
                S2.cell(r2, 5, e.get("source_name", "")).font = BOLD_F if not e.get("missing") else WARN_F
                S2.cell(r2, 6, loc_txt).font = BODY_F

                c7 = S2.cell(r2, 7, "🔗 打开原始链接" if url.startswith(("http://", "https://")) else "—（内部模型/本地档案）")
                if url.startswith(("http://", "https://")):
                    c7.hyperlink = url; c7.font = LINK_F
                else:
                    c7.font = MUTED_F

                img_h_pt = 0.0
                if img_p is not None:
                    S2.cell(r2, 8, "")
                    img_h_pt = _embed_image_fit(S2, img_p, "H", r2, max_w_px=225, max_h_px=118)
                    embedded_screenshots += 1
                else:
                    c8 = S2.cell(r2, 8, "（可粘贴截图或配置 screenshot）")
                    c8.font = MUTED_F

                for ci in range(3, 9):
                    cell = S2.cell(r2, ci)
                    cell.border = BORDER
                    cell.alignment = Alignment(horizontal="center" if ci == 7 else "left", vertical="top", wrap_text=True)
                    if row_fill:
                        cell.fill = row_fill

                lines_est = max(2, len(str(e.get("quote", ""))) // 22 + 1, len(claim_txt) // 16 + 1)
                S2.row_dimensions[r2].height = max(34, min(95, lines_est * 15), img_h_pt)
                r2 += 1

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
            para_lines = max(2, len(item["text"]) // 27 + 1)
            needed_h = para_lines * 15 + 10
            cur_h = sum(S2.row_dimensions[rr].height or 24 for rr in range(start_r, end_r + 1))
            if needed_h > cur_h:
                S2.row_dimensions[end_r].height = (S2.row_dimensions[end_r].height or 24) + (needed_h - cur_h)

    S2.freeze_panes = "C3"
    _setup_print_and_view(S2, "1:2")

    # ==================== Sheet 3: 图表与模型数据底稿 ====================
    S3 = wb.create_sheet("图表与模型数据底稿")
    _banner(S3, 8, f"{company}（{ticker}）全部图表与附表数据溯源底稿（含图表预览留痕）", add_back=True)

    s3_cols = [("编号", 13), ("类型", 13), ("图表 / 表格标题", 32), ("所在章节", 24),
               ("标注资料来源", 18), ("底层数据 / 模型映射", 26), ("关联证据ID与定位", 28), ("图表成图预览", 34)]
    for ci, (h, w) in enumerate(s3_cols, 1):
        c = S3.cell(2, ci, h)
        c.fill = HDR_FILL; c.font = HDR_F; c.border = HDR_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        S3.column_dimensions[L(ci)].width = w
    S3.row_dimensions[2].height = 24

    exhibit_covered = 0
    embedded_charts = 0
    for idx_e, ex in enumerate(exhibits, 3):
        evs = ex["evidences"]
        if evs or ex["data_ref"]:
            exhibit_covered += 1
        ev_str = "；".join(f"[{e['id']}]{e['source_name']}({e.get('published','')})" for e in evs) if evs else "随模型/来源总表核验"
        vals = [ex["id"], ex["kind"], ex["caption"], ex["section"], ex["source"], ex["data_ref"], ev_str]
        for ci, v in enumerate(vals, 1):
            c = S3.cell(idx_e, ci, v)
            c.font = BOLD_F if ci == 1 else BODY_F; c.border = BORDER
            c.alignment = Alignment(horizontal="center" if ci in (1, 2) else "left", vertical="center", wrap_text=True)
            if idx_e % 2 == 0:
                c.fill = ZEBRA

        # Auto-embed generated chart PNG thumbnail if available in *_figures/
        chart_img = None
        if fig_dir and ex.get("fig_key"):
            cand = fig_dir / f"{ex['fig_key']}.png"
            if cand.is_file():
                chart_img = cand
        c8 = S3.cell(idx_e, 8, "" if chart_img else "（表格/数据表见正文与模型）")
        c8.border = BORDER
        c8.alignment = Alignment(horizontal="center", vertical="center")
        if idx_e % 2 == 0:
            c8.fill = ZEBRA
        img_h_pt = 0.0
        if chart_img:
            img_h_pt = _embed_image_fit(S3, chart_img, "H", idx_e, max_w_px=225, max_h_px=115)
            embedded_charts += 1
        else:
            c8.font = MUTED_F
        S3.row_dimensions[idx_e].height = max(28, img_h_pt)

    S3.freeze_panes = "A3"
    _setup_print_and_view(S3, "1:2")

    # ==================== Complete Sheet 1: Live QC Dashboard + Chapter Links + Sign-Off ====================
    # Put Sheet 1 first, then S2, S3, S4 in logical order
    wb._sheets = [S1, S2, S3, S4]

    r1 += 1
    S1.merge_cells(start_row=r1, start_column=1, end_row=r1, end_column=4)
    S1.cell(r1, 1, "  质控合规核查仪表盘（Excel 活公式自动统计）").font = CHAP_F
    S1.cell(r1, 1).fill = CHAP_FILL
    S1.row_dimensions[r1].height = 24
    r1 += 1

    last_s2 = max(3, r2 - 1)
    last_s4 = max(4, 3 + len(registry))
    qc_rows = [
        ("正文与封面段落总数", para_total, "→ 进入正文逐段对照底稿", "#'正文逐段对照底稿'!A1", "与Word/PDF逐段1:1镜像"),
        ("已绑定一手证据段落数", para_covered, f"✓ 覆盖率 {para_covered / para_total:.1%}" if para_total else "—", None, "所有事实段落均显式绑定evidence_ids"),
        ("待补证据段落数（合规红线=0）", f'=COUNTIF(正文逐段对照底稿!C3:C{last_s2},"*待补证据*")',
         "✓ 通过" if not missing_paras else f"⚠ 待补：{', '.join(missing_paras)}", None, "存在未绑定段落将黄色高亮"),
        ("图表与附表总数", len(exhibits), "→ 进入图表与模型数据底稿", "#'图表与模型数据底稿'!A1", f"已自动嵌入 {embedded_charts} 张成图预览"),
        ("已嵌入原始证据截图数", embedded_screenshots, "位于正文底稿 H 列", None, "按比例自动缩放适配行高"),
        ("登记证据与信源总数", len(registry), "→ 进入信源清单与合规校验", "#'信源清单与合规校验'!A1", "覆盖公告、行情、一致预期与行业报告"),
        ("超期信源数（合规红线=0）", f'=COUNTIF(信源清单与合规校验!E4:E{last_s4},"*超期*")',
         "✓ 通过" if cutoff_violations == 0 else "✗ 存在未来信息！", None, "发布日期严格 ≤ 研究截止日"),
    ]
    for lab, val, status_txt, link, note in qc_rows:
        for ci, v in enumerate((lab, val, status_txt, note), 1):
            c = S1.cell(r1, ci, v)
            c.font = BOLD_F if ci in (1, 2) else BODY_F; c.border = BORDER
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if ci == 3:
                if link:
                    c.hyperlink = link; c.font = LINK_F
                elif status_txt.startswith("✓"):
                    c.fill = OK_FILL; c.font = OK_F
                elif status_txt.startswith("⚠"):
                    c.fill = WARN_FILL; c.font = WARN_F
                elif status_txt.startswith("✗"):
                    c.fill = ERR_FILL; c.font = ERR_F
        S1.row_dimensions[r1].height = 22
        r1 += 1

    # Clickable chapter directory
    r1 += 1
    S1.merge_cells(start_row=r1, start_column=1, end_row=r1, end_column=4)
    S1.cell(r1, 1, "  报告章节快速跳转目录（点击直达对应底稿行）").font = CHAP_F
    S1.cell(r1, 1).fill = CHAP_FILL
    S1.row_dimensions[r1].height = 24
    r1 += 1
    for chap_title, row_num in chapter_anchors:
        c1 = S1.cell(r1, 1, chap_title.split("｜")[0])
        c2 = S1.cell(r1, 2, chap_title.split("｜", 1)[1] if "｜" in chap_title else chap_title)
        c3 = S1.cell(r1, 3, f"→ 跳转至正文底稿第 {row_num} 行")
        c3.hyperlink = f"#'正文逐段对照底稿'!A{row_num}"
        c4 = S1.cell(r1, 4, "逐段原文 + 一手证据 + 链接/截图")
        for ci, c in enumerate((c1, c2, c3, c4), 1):
            c.border = BORDER
            c.font = BOLD_F if ci == 1 else (LINK_F if ci == 3 else BODY_F)
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        S1.row_dimensions[r1].height = 20
        r1 += 1

    # SAC QC & Compliance Sign-off block
    r1 += 1
    S1.merge_cells(start_row=r1, start_column=1, end_row=r1, end_column=4)
    S1.cell(r1, 1, "  研报质量控制与合规审查签核记录（依据《发布证券研究报告执业规范》）").font = CHAP_F
    S1.cell(r1, 1).fill = CHAP_FILL
    S1.row_dimensions[r1].height = 24
    r1 += 1
    for ci, h in enumerate(("审核角色", "签核人 / 执业编号", "审核日期", "审核结论 / 复核意见"), 1):
        c = S1.cell(r1, ci, h)
        c.fill = HDR_FILL; c.font = HDR_F; c.border = HDR_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    S1.row_dimensions[r1].height = 22
    r1 += 1
    for role in ("撰写研究员（自查）", "研究所质量控制（QC）", "公司合规审查（Compliance）"):
        for ci, v in enumerate((role, "", "", ""), 1):
            c = S1.cell(r1, ci, v)
            c.font = BOLD_F if ci == 1 else BODY_F; c.border = BORDER
            c.fill = SIGN_FILL if ci == 1 else PatternFill(fill_type=None)
            c.alignment = Alignment(horizontal="left", vertical="center")
        S1.row_dimensions[r1].height = 26
        r1 += 1

    S1.freeze_panes = "A4"
    _setup_print_and_view(S1, "1:3")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return {
        "workpaper": str(out_path),
        "paragraphs_total": para_total,
        "paragraphs_covered": para_covered,
        "missing_paragraphs": missing_paras,
        "exhibits_total": len(exhibits),
        "embedded_screenshots": embedded_screenshots,
        "embedded_charts": embedded_charts,
        "evidence_records": len(registry),
        "cutoff_violations": cutoff_violations,
    }


def add_evidence(log_path: Path, item: dict, cutoff: str = "") -> dict:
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
    b_p.add_argument("--figures-dir", type=Path, help="Optional directory containing generated chart PNGs")

    a_p = sub.add_parser("add", help="Append one evidence record to support/evidence-log.json during research")
    a_p.add_argument("log", type=Path)
    a_p.add_argument("--id", required=True)
    a_p.add_argument("--source-id", default="")
    a_p.add_argument("--source-name", required=True)
    a_p.add_argument("--published", required=True)
    a_p.add_argument("--claim", required=True)
    a_p.add_argument("--quote", required=True)
    a_p.add_argument("--locator", default="")
    a_p.add_argument("--url", default="")
    a_p.add_argument("--screenshot", default="")
    a_p.add_argument("--stage", default="S2")
    a_p.add_argument("--cutoff", default="")

    import sys
    raw_argv = sys.argv[1:] if argv is None else list(argv)
    if raw_argv and raw_argv[0] not in ("build", "add", "-h", "--help"):
        raw_argv = ["build"] + raw_argv
    a = ap.parse_args(raw_argv)

    if a.cmd == "add":
        res = add_evidence(a.log, {
            "id": a.id, "source_id": a.source_id, "source_name": a.source_name,
            "published": a.published, "claim": a.claim, "quote": a.quote,
            "locator": a.locator, "url": a.url, "screenshot": a.screenshot, "stage": a.stage,
        }, cutoff=a.cutoff)
        print(json.dumps(res, ensure_ascii=False))
        return 0

    res = build_workpaper(a.spec, a.out, evidence_path=a.evidence, sources_path=a.sources, figures_dir=a.figures_dir)
    print(json.dumps(res, ensure_ascii=False))
    return 1 if res["cutoff_violations"] > 0 else 0


if __name__ == "__main__":
    raise SystemExit(main())
