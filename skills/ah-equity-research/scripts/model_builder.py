#!/usr/bin/env python3
"""Driver-based three-statement model and DCF, written to Excel with live formulas.

    python model_builder.py model-inputs.json --out 估值模型.xlsx
           [--json values.json] [--recalc] [--emit-bridge support/]

Conventions follow institutional sell-side & Anthropic financial-services standards (Apache-2.0):
- Blue (#0000FF) = input, Black (#000000) = same-sheet formula, Green (#008000) = cross-sheet link;
- Optional `分部预测` sheet (`segments`): bottom-up revenue & gross profit by business line driving `利润表`;
- Optional granular OpEx (`rd_ratio`, `sales_ratio`, `admin_ratio`, `surtax_ratio`) on `利润表`;
- Optional multi-year historical actuals (`history`) alongside 5–10Y forecast years;
- Optional CAPM `WACC` build-up sheet (`dcf.wacc_build`) dynamically linked to `假设` and `DCF`;
- Explicit AR / Inventory / AP working-capital schedule on `资产负债表` when DSO/DIO/DPO is used;
- Optional `财务比率` sheet with live growth, margin, ROE, ROIC, and cash-conversion formulas;
- Scenario switch (1 中性 / 2 乐观 / 3 悲观) on `假设` drives every statement;
- Dual Terminal Value: Perpetuity Growth + Implied Exit EV/EBITDA, plus optional Exit Multiple cross-check;
- Automated `validate_model()` audit checks + `--recalc` (Excel COM) + `--emit-bridge` (S1/S3).
"""
from __future__ import annotations
import argparse, json, math
from pathlib import Path
from typing import Any

DRIVERS = [("revenue_growth", "收入增速"), ("gross_margin", "毛利率"), ("opex_ratio", "期间费用率（不含折旧摊销）"),
           ("da_ratio", "折旧摊销/收入"), ("capex_ratio", "资本开支/收入"), ("nwc_ratio", "营运资本/收入"), ("tax_rate", "所得税率")]
GRANULAR_OPEX = [("rd_ratio", "研发费用率（不含折旧摊销）"), ("sales_ratio", "销售费用率（不含折旧摊销）"),
                 ("admin_ratio", "管理费用率（不含折旧摊销）"), ("surtax_ratio", "税金及附加/收入")]
SCEN = ["中性", "乐观", "悲观"]
DAY_DRIVERS = [("dso", "应收账款周转天数"), ("dio", "存货周转天数"), ("dpo", "应付账款周转天数")]


def _has_granular_opex(inp: dict) -> bool:
    s0 = inp["scenarios"]["中性"]
    return all(k in s0 for k, _ in GRANULAR_OPEX)


def _has_segments(inp: dict) -> bool:
    segs = inp.get("segments")
    return isinstance(segs, list) and len(segs) >= 2


def drivers(inp: dict) -> list[tuple[str, str]]:
    scenarios = inp["scenarios"].values()
    use_days = any(k in s for s in scenarios for k, _ in DAY_DRIVERS)
    if use_days:
        for s in scenarios:
            for key, _ in DAY_DRIVERS:
                values = s.get(key, [])
                if len(values) != len(inp["years"]) or any(not math.isfinite(v) or v < 0 for v in values):
                    raise ValueError(f"{key}: provide one finite nonnegative value per forecast year")
    base_list = [item for item in DRIVERS if not (use_days and item[0] == "nwc_ratio")]
    if _has_segments(inp):
        base_list = [item for item in base_list if item[0] not in ("revenue_growth", "gross_margin")]
    if _has_granular_opex(inp):
        idx = next(i for i, item in enumerate(base_list) if item[0] == "opex_ratio")
        base_list = base_list[:idx] + GRANULAR_OPEX + base_list[idx + 1:]
    if use_days:
        base_list = base_list + DAY_DRIVERS
    return base_list


def _effective_wacc(inp: dict) -> float:
    dc = inp["dcf"]
    wb = dc.get("wacc_build")
    if wb:
        ke = wb["rf"] + wb["beta"] * wb["erp"]
        kd_after = wb["kd_pretax"] * (1.0 - wb["tax_rate"])
        tot = wb.get("equity_value_mkt", 0.0) + wb.get("debt_value", 0.0)
        we = wb["equity_value_mkt"] / tot if tot > 0 else wb.get("equity_weight", 1.0)
        wd = 1.0 - we
        return we * ke + wd * kd_after
    return dc["wacc"]


def _first_period(dc: dict) -> float:
    if "first_period" in dc and dc["first_period"] is not None:
        return float(dc["first_period"])
    return 0.5 if dc.get("mid_year") else 1.0


# ---------- python engine (the same arithmetic the formulas perform) ----------
def compute(inp: dict, scenario: str = "中性") -> dict:
    b, n = inp["base"], len(inp["years"])
    scen_dict = inp["scenarios"].get(scenario) or inp["scenarios"]["中性"]
    d = {k: scen_dict[k] for k, _ in drivers(inp)}
    use_segs = _has_segments(inp)
    granular = _has_granular_opex(inp)
    r_cash = inp.get("interest_rate_on_cash", 0.0)
    r_debt = inp.get("interest_rate_on_debt", 0.0)
    payout = inp.get("payout", 0.0)
    debt = b.get("debt", 0.0)
    mi = b.get("minority_interest", 0.0)

    out = {k: [] for k in ("revenue", "gross_profit", "opex", "da", "ebit", "ebitda", "interest", "pbt", "tax",
                           "net_income", "capex", "ar", "inventory", "ap", "nwc", "d_nwc", "cfo", "dividends",
                           "cash", "ppe", "equity", "assets", "liab_equity", "fcff")}
    seg_revs: dict[str, list[float]] = {}
    if use_segs:
        seg_cur = {s["name"]: float(s["base_revenue"]) for s in inp["segments"]}
        seg_revs = {s["name"]: [] for s in inp["segments"]}
    rev, cash, nwc, ppe, eq = b["revenue"], b["cash"], b["nwc"], b["ppe"], b["equity"]
    for t in range(n):
        if use_segs:
            tot_rev, tot_gp = 0.0, 0.0
            for s in inp["segments"]:
                sc_s = s["scenarios"].get(scenario) or s["scenarios"]["中性"]
                sr = seg_cur[s["name"]] * (1.0 + sc_s["growth"][t])
                seg_cur[s["name"]] = sr
                seg_revs[s["name"]].append(sr)
                tot_rev += sr
                tot_gp += sr * sc_s["gross_margin"][t]
            rev, gp = tot_rev, tot_gp
        else:
            rev = rev * (1.0 + d["revenue_growth"][t])
            gp = rev * d["gross_margin"][t]
        cogs = rev - gp
        if granular:
            opex = rev * (d["rd_ratio"][t] + d["sales_ratio"][t] + d["admin_ratio"][t] + d["surtax_ratio"][t])
        else:
            opex = rev * d["opex_ratio"][t]
        da = rev * d["da_ratio"][t]
        ebit = gp - opex - da
        ebitda = ebit + da
        net_int = cash * r_cash - debt * r_debt
        pbt = ebit + net_int
        tax = max(pbt, 0.0) * d["tax_rate"][t]
        ni = pbt - tax
        capex = rev * d["capex_ratio"][t]
        if "dso" in d:
            ar = rev * d["dso"][t] / 365.0
            inv = cogs * d["dio"][t] / 365.0
            ap = cogs * d["dpo"][t] / 365.0
            new_nwc = ar + inv - ap
        else:
            ar = inv = ap = 0.0
            new_nwc = rev * d["nwc_ratio"][t]
        dn = new_nwc - nwc
        cfo = ni + da - dn
        div = max(ni, 0.0) * payout
        cash = cash + cfo - capex - div
        ppe = ppe + capex - da
        nwc = new_nwc
        eq = eq + ni - div
        assets = cash + nwc + ppe + b.get("other_assets", 0.0)
        le = debt + mi + b.get("other_liabilities", 0.0) + eq
        fcff = ebit * (1.0 - d["tax_rate"][t]) + da - capex - dn
        for k, v in zip(out, (rev, gp, opex, da, ebit, ebitda, net_int, pbt, tax, ni, capex, ar, inv, ap, nwc, dn,
                              cfo, div, cash, ppe, eq, assets, le, fcff)):
            out[k].append(v)

    dc = inp["dcf"]
    w0 = _effective_wacc(inp)
    g0 = dc["g"]
    per = [_first_period(dc) + t for t in range(n)]
    net_cash_adj = b["cash"] - debt - mi

    def value(w: float, g: float) -> tuple[float, float, float, float]:
        pv = sum(f / (1 + w) ** p for f, p in zip(out["fcff"], per))
        tv_undisc = out["fcff"][-1] * (1 + g) / (w - g)
        tv_pv = tv_undisc / (1 + w) ** per[-1]
        ev = pv + tv_pv
        ps = (ev + net_cash_adj) / dc["shares"]
        return ps, tv_pv / ev if ev else 0.0, ev, tv_undisc

    ps, tvs, ev, tv_undisc = value(w0, g0)
    implied_exit_ebitda = tv_undisc / out["ebitda"][-1] if out["ebitda"][-1] > 0 else None

    # Terminal ROIC & EBIT margin + Implied WACC at current market price
    ic_last = out["nwc"][-1] + out["ppe"][-1] + b.get("other_assets", 0.0) - b.get("other_liabilities", 0.0)
    nopat_last = out["ebit"][-1] * (1.0 - d["tax_rate"][-1])
    terminal_roic = (nopat_last / ic_last) if ic_last > 0 else None
    terminal_ebit_margin = (out["ebit"][-1] / out["revenue"][-1]) if out["revenue"][-1] > 0 else None
    implied_wacc = None
    mkt_price = dc.get("price")
    if mkt_price and mkt_price > 0 and out["fcff"][-1] > 0:
        lo_w, hi_w = g0 + 0.005, 0.30
        if value(lo_w, g0)[0] >= mkt_price >= value(hi_w, g0)[0]:
            for _ in range(45):
                mid_w = 0.5 * (lo_w + hi_w)
                if value(mid_w, g0)[0] > mkt_price:
                    lo_w = mid_w
                else:
                    hi_w = mid_w
            implied_wacc = round(0.5 * (lo_w + hi_w), 4)

    result: dict[str, Any] = dict(out)
    if use_segs:
        result["segment_revenues"] = seg_revs
    result.update({
        "wacc": w0,
        "g": g0,
        "ev": ev,
        "equity_value": ev + net_cash_adj,
        "net_cash_adj": net_cash_adj,
        "per_share": ps,
        "tv_share": tvs,
        "implied_exit_ebitda": implied_exit_ebitda,
        "implied_wacc": implied_wacc,
        "terminal_ebit_margin": terminal_ebit_margin,
        "terminal_roic": terminal_roic,
        "periods": per,
        "grid": [[value(w, g)[0] for g in dc.get("g_grid", [g0])] for w in dc.get("wacc_grid", [w0])],
    })

    em = dc.get("exit_ebitda_multiple")
    if em is not None and out["ebitda"][-1] > 0:
        pv_explicit = sum(f / (1 + w0) ** p for f, p in zip(out["fcff"], per))
        tv_exit = out["ebitda"][-1] * em
        tv_exit_pv = tv_exit / (1 + w0) ** per[-1]
        ev_exit = pv_explicit + tv_exit_pv
        ps_exit = (ev_exit + net_cash_adj) / dc["shares"]
        fcff_last = out["fcff"][-1]
        g_imp = (tv_exit * w0 - fcff_last) / (tv_exit + fcff_last) if (tv_exit + fcff_last) != 0 else None
        result["exit_multiple_check"] = {
            "multiple": em,
            "tv_undisc": tv_exit,
            "tv_pv": tv_exit_pv,
            "ev": ev_exit,
            "per_share": ps_exit,
            "tv_share": tv_exit_pv / ev_exit if ev_exit else 0.0,
            "implied_g": g_imp,
        }
    return result


# ---------- institutional validation checks ----------
def validate_model(inp: dict, results: dict[str, dict]) -> list[dict]:
    checks: list[dict] = []
    dc = inp["dcf"]
    base = results["中性"]
    w0, g0 = base["wacc"], base["g"]

    for sname, res in results.items():
        gap = max(abs(a - b) for a, b in zip(res["assets"], res["liab_equity"]))
        if gap > 1e-4:
            checks.append({"level": "error", "code": "balance_gap",
                           "message": f"情景[{sname}]资产负债表不平，最大差额 {gap:.4f}"})

    if w0 <= g0:
        checks.append({"level": "error", "code": "wacc_le_g",
                       "message": f"WACC ({w0:.2%}) 必须大于永续增长率 ({g0:.2%})"})
    if w0 < 0.05 or w0 > 0.16:
        checks.append({"level": "warn", "code": "wacc_range",
                       "message": f"WACC ({w0:.2%}) 超出常见区间 5%–16%，请复核无风险利率、Beta 与资本结构"})
    rf = (dc.get("wacc_build") or {}).get("rf", 0.025)
    if g0 > rf + 0.02:
        checks.append({"level": "warn", "code": "g_above_rf",
                       "message": f"永续增长率 ({g0:.2%}) 明显高于无风险利率 ({rf:.2%})，请说明长期名义增长依据"})
    if base["tv_share"] > 0.75:
        checks.append({"level": "warn", "code": "tv_share_high",
                       "message": f"终值占企业价值 {base['tv_share']:.1%}（>75%），估值高度依赖远期假设"})

    # Effective last-year revenue growth
    revs = base["revenue"]
    last_g = (revs[-1] / revs[-2] - 1.0) if len(revs) >= 2 and revs[-2] > 0 else 0.0
    if last_g - g0 > 0.15:
        checks.append({"level": "warn", "code": "growth_cliff",
                       "message": f"显性期末年收入增速 {last_g:.1%} 与永续增长率 {g0:.1%} 存在明显断档，建议延长显性期或平滑收敛"})

    base_scen = inp["scenarios"]["中性"]
    if g0 >= 0.02 and base_scen["capex_ratio"][-1] < base_scen["da_ratio"][-1] * 0.8:
        checks.append({"level": "warn", "code": "reinvestment_low",
                       "message": "末年资本开支显著低于折旧摊销但假设正永续增长，请核对稳态再投资一致性"})

    em_chk = base.get("exit_multiple_check")
    if em_chk and base["per_share"] > 0:
        diff = abs(em_chk["per_share"] - base["per_share"]) / abs(base["per_share"])
        if diff > 0.20:
            checks.append({"level": "warn", "code": "tv_method_divergence",
                           "message": f"永续增长法({base['per_share']:.2f})与退出倍数法({em_chk['per_share']:.2f})每股价值偏离 {diff:.1%}（>20%）"})

    # Asset-light / fabless D&A overstatement guard
    b0 = inp["base"]
    if b0["revenue"] > 0 and base["revenue"][-1] / b0["revenue"] > 3.0 and b0["ppe"] / b0["revenue"] < 0.8:
        if base_scen["da_ratio"][-1] > 0.05:
            checks.append({"level": "warn", "code": "fabless_da_drift",
                           "message": f"轻资产高成长公司收入扩张超3倍但末年折旧摊销率仍高达 {base_scen['da_ratio'][-1]:.1%}，请核对是否高估稳态折旧与资本开支"})

    # Large market-price gap guard: force re-examination of assumptions before accepting >35% divergence
    mkt_price = dc.get("price")
    if mkt_price and mkt_price > 0 and base["per_share"] > 0:
        gap_pct = base["per_share"] / mkt_price - 1.0
        if abs(gap_pct) > 0.35:
            iw = f"（现价隐含WACC {base['implied_wacc']:.2%}）" if base.get("implied_wacc") else ""
            checks.append({"level": "warn", "code": "large_price_gap",
                           "message": f"DCF每股价值({base['per_share']:.2f})较当前股价({mkt_price:.2f})偏离 {gap_pct:+.1%}{iw}，请复核D&A/CapEx规模效应、稳态利润率与WACC合理性"})

    meta = inp.get("assumptions_meta")
    if meta:
        ai_keys = [k for k, v in meta.items() if isinstance(v, dict) and "ai_estimate" in str(v.get("source", ""))]
        if ai_keys:
            checks.append({"level": "info", "code": "ai_assumptions",
                           "message": f"以下假设包含自动估算基线，成稿前请结合研究复核：{', '.join(ai_keys)}"})
    return checks


# ---------- Excel writer (formulas) ----------
def write_xlsx(inp: dict, path: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter as L

    wb = Workbook()
    n = len(inp["years"])
    yrs = inp["years"]
    u = inp.get("unit", "百万元")
    hist: list[dict] = inp.get("history") or []
    use_segs = _has_segments(inp)
    granular = _has_granular_opex(inp)
    has_hist = len(hist) > 1
    hist_cols = len(hist) if has_hist else 1
    base_col_idx = 1 + hist_cols
    base_col = L(base_col_idx)
    proj_start_idx = base_col_idx + 1
    col = lambda t: L(proj_start_idx + t)

    BLUE = Font(color="0000FF")
    BLACK = Font(color="000000")
    GREEN = Font(color="008000")
    BOLD = Font(bold=True)
    SEC = PatternFill("solid", fgColor="1F4E79")
    HDR = PatternFill("solid", fgColor="D9E1F2")
    HIST_HDR = PatternFill("solid", fgColor="EDEDED")
    CHK = PatternFill("solid", fgColor="BDD7EE")

    def header(ws, title: str, row: int = 1, include_history: bool = True) -> None:
        h_cols = hist_cols if include_history else 1
        end_c = 1 + h_cols + n
        ws.cell(row, 1, title).font = Font(color="FFFFFF", bold=True)
        for c in range(1, end_c + 1):
            ws.cell(row, c).fill = SEC
        ws.cell(row + 1, 1, f"单位：{u}").font = Font(italic=True, color="595959")
        if include_history and has_hist:
            for idx, h in enumerate(hist):
                ws.cell(row + 1, 2 + idx, h["year"]).fill = HIST_HDR
        else:
            ws.cell(row + 1, 2, inp["base_year"]).fill = HDR
        f_start = (2 + h_cols) if (include_history and has_hist) else 3
        for t, y in enumerate(yrs):
            ws.cell(row + 1, f_start + t, y).fill = HDR
        for c in range(1, end_c + 1):
            ws.cell(row + 1, c).font = BOLD
        ws.column_dimensions["A"].width = 34
        for c in range(2, end_c + 1):
            ws.column_dimensions[L(c)].width = 12

    # 1. 假设 sheet
    A = wb.active
    A.title = "假设"
    header(A, f"{inp['company']}：经营与估值假设", include_history=False)
    a_col = lambda t: L(3 + t)
    A["A4"] = "情景开关（1 中性 / 2 乐观 / 3 悲观）"
    A["B4"] = 1
    A["B4"].font = BLUE
    r = 6
    live: dict[str, int] = {}
    for k, label in drivers(inp):
        fmt = "0.0" if (k, label) in DAY_DRIVERS else "0.0%"
        A.cell(r, 1, label).font = BOLD
        r += 1
        rows = {}
        for s in SCEN:
            vals = (inp["scenarios"].get(s) or inp["scenarios"]["中性"])[k]
            A.cell(r, 1, f"  {s}")
            for t, v in enumerate(vals):
                c = A.cell(r, 3 + t, v)
                c.font = BLUE
                c.number_format = fmt
            rows[s] = r
            r += 1
        A.cell(r, 1, "  采用值").font = BOLD
        for t in range(n):
            c = A.cell(r, 3 + t, f"=CHOOSE($B$4,{a_col(t)}{rows['中性']},{a_col(t)}{rows['乐观']},{a_col(t)}{rows['悲观']})")
            c.number_format = fmt
        live[k] = r
        r += 2

    dc = inp["dcf"]
    wacc_build = dc.get("wacc_build")
    params = [
        ("WACC", "=WACC!B14" if wacc_build else dc["wacc"], "0.00%"),
        ("永续增长率", dc["g"], "0.00%"),
        ("总股本", dc["shares"], "#,##0.00"),
        ("首期折现期（年）", _first_period(dc), "0.00"),
        ("现金利息收益率", inp.get("interest_rate_on_cash", 0.0), "0.00%"),
        ("有息负债利率", inp.get("interest_rate_on_debt", 0.0), "0.00%"),
        ("分红率", inp.get("payout", 0.0), "0%"),
    ]
    prm: dict[str, str] = {}
    A.cell(r, 1, "估值与其他参数").font = BOLD
    r += 1
    for label, v, fmt in params:
        A.cell(r, 1, label)
        c = A.cell(r, 2, v)
        c.font = GREEN if (isinstance(v, str) and v.startswith("=")) else BLUE
        c.number_format = fmt
        prm[label] = f"假设!$B${r}"
        r += 1

    b = inp["base"]
    A.cell(r + 1, 1, "基期资产负债（基期列）").font = BOLD
    r += 2
    basecell: dict[str, str] = {}
    for k, label in (("revenue", "营业收入"), ("cash", "货币资金"), ("ar", "应收账款"), ("inventory", "存货"),
                     ("ap", "应付账款"), ("nwc", "营运资本"), ("ppe", "固定资产"), ("other_assets", "其他资产"),
                     ("debt", "有息负债"), ("minority_interest", "少数股东权益"), ("other_liabilities", "其他负债"),
                     ("equity", "股东权益")):
        A.cell(r, 1, label)
        c = A.cell(r, 2, b.get(k, 0.0))
        c.font = BLUE
        c.number_format = "#,##0.0"
        basecell[k] = f"假设!$B${r}"
        r += 1

    if inp.get("assumptions_meta"):
        r += 1
        A.cell(r, 1, "假设来源标注（fact / consensus / ai_estimate / user_override）").font = BOLD
        r += 1
        for mk, mv in inp["assumptions_meta"].items():
            if isinstance(mv, dict):
                A.cell(r, 1, mk)
                A.cell(r, 2, mv.get("source", ""))
                A.cell(r, 3, mv.get("detail", ""))
                r += 1

    drv = lambda k, t: f"假设!{a_col(t)}{live[k]}"

    # Optional WACC sheet
    if wacc_build:
        W = wb.create_sheet("WACC")
        W.cell(1, 1, f"{inp['company']}：加权平均资本成本（WACC）测算").font = Font(color="FFFFFF", bold=True)
        for ci in range(1, 4):
            W.cell(1, ci).fill = SEC
        W.column_dimensions["A"].width = 30
        W.column_dimensions["B"].width = 16
        W.column_dimensions["C"].width = 38
        wrows = [
            (3, "无风险利率（Rf）", wacc_build["rf"], "0.00%", "10年期国债收益率"),
            (4, "调整后 Beta", wacc_build["beta"], "0.000", f"Blume调整（原始Beta={wacc_build.get('beta_raw', wacc_build['beta'])}）"),
            (5, "市场风险溢价（ERP）", wacc_build["erp"], "0.00%", "A/H股长期股权风险溢价"),
            (6, "股权资本成本（Ke）", "=B3+B4*B5", "0.00%", "CAPM = Rf + Beta × ERP"),
            (7, "税前债务成本（Kd）", wacc_build["kd_pretax"], "0.00%", "历史利息费用/有息负债估算"),
            (8, "边际所得税率", wacc_build["tax_rate"], "0.00%", "用于利息税盾"),
            (9, "税后债务成本", "=B7*(1-B8)", "0.00%", "Kd × (1 − T)"),
            (10, f"股权市值（{u}）", wacc_build["equity_value_mkt"], "#,##0.0", "截止日总市值"),
            (11, f"有息负债（{u}）", wacc_build["debt_value"], "#,##0.0", "基期有息负债"),
            (12, "股权权重（We）", "=IF(B10+B11>0,B10/(B10+B11),1)", "0.0%", "市值权重"),
            (13, "债务权重（Wd）", "=1-B12", "0.0%", "债务权重"),
            (14, "加权平均资本成本（WACC）", "=B6*B12+B9*B13", "0.00%", "Ke×We + Kd(1−T)×Wd"),
        ]
        for rr, lab, val, fmt, note in wrows:
            W.cell(rr, 1, lab).font = BOLD if rr in (6, 9, 14) else BLACK
            c = W.cell(rr, 2, val)
            c.font = BLACK if (isinstance(val, str) and val.startswith("=")) else BLUE
            if rr == 14:
                c.font = BOLD
            c.number_format = fmt
            W.cell(rr, 3, note).font = Font(color="595959", size=9)

    # Optional 分部预测 sheet
    seg_tot_rev_row = seg_tot_gp_row = None
    if use_segs:
        S = wb.create_sheet("分部预测")
        header(S, f"{inp['company']}：分业务收入与毛利拆解", include_history=True)
        sr = 3
        rev_rows, gp_rows = [], []
        for seg in inp["segments"]:
            S.cell(sr, 1, f"【{seg['name']}】").font = BOLD
            sr += 1
            # Growth scenario rows (3 scenarios + chosen)
            g_rows = {}
            for sname in SCEN:
                vals = (seg["scenarios"].get(sname) or seg["scenarios"]["中性"])["growth"]
                S.cell(sr, 1, f"  收入增速（{sname}）")
                for t, v in enumerate(vals):
                    c = S.cell(sr, proj_start_idx + t, v)
                    c.font = BLUE
                    c.number_format = "0.0%"
                g_rows[sname] = sr
                sr += 1
            g_live = sr
            S.cell(sr, 1, "  采用增速").font = BOLD
            for t in range(n):
                cc = col(t)
                c = S.cell(sr, proj_start_idx + t, f"=CHOOSE(假设!$B$4,{cc}{g_rows['中性']},{cc}{g_rows['乐观']},{cc}{g_rows['悲观']})")
                c.number_format = "0.0%"
            sr += 1
            # Revenue row
            r_row = sr
            rev_rows.append(r_row)
            S.cell(r_row, 1, f"  {seg['name']}：收入").font = BOLD
            if has_hist:
                for idx, h in enumerate(hist):
                    hc = L(2 + idx)
                    S[f"{hc}{r_row}"] = seg.get("history", {}).get(h["year"], {}).get("revenue", 0.0)
                    S[f"{hc}{r_row}"].font = BLUE
                    S[f"{hc}{r_row}"].number_format = "#,##0.0"
            else:
                S[f"B{r_row}"] = seg["base_revenue"]
                S[f"B{r_row}"].font = BLUE
                S[f"B{r_row}"].number_format = "#,##0.0"
            for t in range(n):
                cc, pp = col(t), (col(t - 1) if t else base_col)
                S[f"{cc}{r_row}"] = f"={pp}{r_row}*(1+{cc}{g_live})"
                S[f"{cc}{r_row}"].number_format = "#,##0.0"
            sr += 1
            # Gross margin scenario rows
            gm_rows = {}
            for sname in SCEN:
                vals = (seg["scenarios"].get(sname) or seg["scenarios"]["中性"])["gross_margin"]
                S.cell(sr, 1, f"  毛利率（{sname}）")
                for t, v in enumerate(vals):
                    c = S.cell(sr, proj_start_idx + t, v)
                    c.font = BLUE
                    c.number_format = "0.0%"
                gm_rows[sname] = sr
                sr += 1
            gm_live = sr
            S.cell(sr, 1, "  采用毛利率").font = BOLD
            if has_hist:
                for idx, h in enumerate(hist):
                    hc = L(2 + idx)
                    S[f"{hc}{gm_live}"] = seg.get("history", {}).get(h["year"], {}).get("gross_margin", 0.0)
                    S[f"{hc}{gm_live}"].font = BLUE
                    S[f"{hc}{gm_live}"].number_format = "0.0%"
            for t in range(n):
                cc = col(t)
                c = S.cell(sr, proj_start_idx + t, f"=CHOOSE(假设!$B$4,{cc}{gm_rows['中性']},{cc}{gm_rows['乐观']},{cc}{gm_rows['悲观']})")
                c.number_format = "0.0%"
            sr += 1
            # Gross profit row
            gp_row = sr
            gp_rows.append(gp_row)
            S.cell(gp_row, 1, f"  {seg['name']}：毛利")
            if has_hist:
                for idx in range(len(hist)):
                    hc = L(2 + idx)
                    S[f"{hc}{gp_row}"] = f"={hc}{r_row}*{hc}{gm_live}"
                    S[f"{hc}{gp_row}"].number_format = "#,##0.0"
            for t in range(n):
                cc = col(t)
                S[f"{cc}{gp_row}"] = f"={cc}{r_row}*{cc}{gm_live}"
                S[f"{cc}{gp_row}"].number_format = "#,##0.0"
            sr += 2

        seg_tot_rev_row = sr
        seg_tot_gp_row = sr + 1
        S.cell(seg_tot_rev_row, 1, "分部营业收入合计").font = BOLD
        S.cell(seg_tot_gp_row, 1, "分部毛利合计").font = BOLD
        S.cell(sr + 2, 1, "综合毛利率").font = BOLD
        all_cols = [L(2 + idx) for idx in range(hist_cols)] + [col(t) for t in range(n)]
        for cc in all_cols:
            S[f"{cc}{seg_tot_rev_row}"] = "=" + "+".join(f"{cc}{rr}" for rr in rev_rows)
            S[f"{cc}{seg_tot_rev_row}"].font = BOLD
            S[f"{cc}{seg_tot_rev_row}"].number_format = "#,##0.0"
            S[f"{cc}{seg_tot_gp_row}"] = "=" + "+".join(f"{cc}{rr}" for rr in gp_rows)
            S[f"{cc}{seg_tot_gp_row}"].font = BOLD
            S[f"{cc}{seg_tot_gp_row}"].number_format = "#,##0.0"
            S[f"{cc}{sr + 2}"] = f"=IF({cc}{seg_tot_rev_row}>0,{cc}{seg_tot_gp_row}/{cc}{seg_tot_rev_row},0)"
            S[f"{cc}{sr + 2}"].number_format = "0.0%"

    # 2. 利润表 (row layout adapts cleanly when granular OpEx is enabled)
    I = wb.create_sheet("利润表")
    header(I, "利润表", include_history=True)
    if granular:
        rows_i = ["营业收入", "营业成本", "毛利", "研发费用（不含折旧摊销）", "销售费用（不含折旧摊销）",
                  "管理费用（不含折旧摊销）", "税金及附加", "折旧摊销", "息税前利润", "净利息收支",
                  "利润总额", "所得税", "净利润", "EBITDA"]
        r_rev, r_cogs, r_gp, r_rd, r_sl, r_ad, r_st, r_da, r_ebit, r_int, r_pbt, r_tax, r_ni, r_ebitda = range(3, 17)
    else:
        rows_i = ["营业收入", "营业成本", "毛利", "期间费用（不含折旧摊销）", "折旧摊销", "息税前利润",
                  "净利息收支", "利润总额", "所得税", "净利润", "EBITDA"]
        r_rev, r_cogs, r_gp, r_opex, r_da, r_ebit, r_int, r_pbt, r_tax, r_ni, r_ebitda = range(3, 14)

    for idx_r, lab in enumerate(rows_i):
        I.cell(3 + idx_r, 1, lab).font = BOLD if lab in ("营业收入", "毛利", "息税前利润", "净利润", "EBITDA") else BLACK

    if has_hist:
        for idx, h in enumerate(hist):
            hc = L(2 + idx)
            vals = {
                r_rev: h["revenue"],
                r_cogs: h.get("cogs", h["revenue"] - h.get("gross_profit", 0.0)),
                r_gp: f"={hc}{r_rev}-{hc}{r_cogs}",
                r_da: h.get("da", 0.0),
                r_int: h.get("interest_income", 0.0) - h.get("interest_expense", 0.0),
                r_pbt: h.get("pbt", 0.0),
                r_tax: h.get("tax", 0.0),
                r_ni: h.get("net_income_parent", h.get("net_income", 0.0)),
                r_ebitda: f"={hc}{r_ebit}+{hc}{r_da}",
            }
            if granular:
                vals.update({r_rd: h.get("rd_exp", 0.0), r_sl: h.get("sales_exp", 0.0),
                             r_ad: h.get("admin_exp", 0.0), r_st: h.get("surtax", 0.0),
                             r_ebit: f"={hc}{r_gp}-SUM({hc}{r_rd}:{hc}{r_st})-{hc}{r_da}"})
            else:
                vals.update({r_opex: h.get("opex", 0.0), r_ebit: f"={hc}{r_gp}-{hc}{r_opex}-{hc}{r_da}"})
            for rr, val in vals.items():
                cell = I[f"{hc}{rr}"]
                cell.value = val
                cell.font = BLACK if (isinstance(val, str) and val.startswith("=")) else BLUE
                cell.number_format = "#,##0.0"
    else:
        I[f"B{r_rev}"] = f"={basecell['revenue']}"
        I[f"B{r_rev}"].font = GREEN
        I[f"B{r_rev}"].number_format = "#,##0.0"

    for t in range(n):
        c, p = col(t), (col(t - 1) if t else base_col)
        f = {
            r_rev: f"=分部预测!{c}{seg_tot_rev_row}" if use_segs else f"={p}{r_rev}*(1+{drv('revenue_growth', t)})",
            r_gp: f"=分部预测!{c}{seg_tot_gp_row}" if use_segs else f"={c}{r_rev}*{drv('gross_margin', t)}",
            r_cogs: f"={c}{r_rev}-{c}{r_gp}",
            r_da: f"={c}{r_rev}*{drv('da_ratio', t)}",
            r_int: f"=资产负债表!{p}3*{prm['现金利息收益率']}-资产负债表!{p}8*{prm['有息负债利率']}",
            r_pbt: f"={c}{r_ebit}+{c}{r_int}",
            r_tax: f"=MAX({c}{r_pbt},0)*{drv('tax_rate', t)}",
            r_ni: f"={c}{r_pbt}-{c}{r_tax}",
            r_ebitda: f"={c}{r_ebit}+{c}{r_da}",
        }
        if granular:
            f.update({
                r_rd: f"={c}{r_rev}*{drv('rd_ratio', t)}",
                r_sl: f"={c}{r_rev}*{drv('sales_ratio', t)}",
                r_ad: f"={c}{r_rev}*{drv('admin_ratio', t)}",
                r_st: f"={c}{r_rev}*{drv('surtax_ratio', t)}",
                r_ebit: f"={c}{r_gp}-SUM({c}{r_rd}:{c}{r_st})-{c}{r_da}",
            })
        else:
            f.update({
                r_opex: f"={c}{r_rev}*{drv('opex_ratio', t)}",
                r_ebit: f"={c}{r_gp}-{c}{r_opex}-{c}{r_da}",
            })
        for rr, fm in f.items():
            I[f"{c}{rr}"] = fm
            I[f"{c}{rr}"].font = GREEN if (use_segs and rr in (r_rev, r_gp)) else BLACK
            I[f"{c}{rr}"].number_format = "#,##0.0"

    # 3. 资产负债表 (rows 3-12 invariant; optional WC detail in rows 14-17 when DSO/DIO/DPO active)
    B = wb.create_sheet("资产负债表")
    header(B, "资产负债表", include_history=True)
    rows_b = ["货币资金", "营运资本", "固定资产与无形资产", "其他资产", "资产合计",
              "有息负债", "少数股东权益", "其他负债", "股东权益", "负债与权益合计"]
    for k, lab in enumerate(rows_b):
        B.cell(3 + k, 1, lab).font = BOLD if lab in ("资产合计", "负债与权益合计") else BLACK

    use_wc_detail = "dso" in live
    if use_wc_detail:
        B.cell(14, 1, "附：营运资本明细（按周转天数）").font = BOLD
        B.cell(15, 1, "  应收账款（DSO）")
        B.cell(16, 1, "  存货（DIO）")
        B.cell(17, 1, "  应付账款（DPO）")

    if has_hist:
        for idx, h in enumerate(hist):
            hc = L(2 + idx)
            is_base = (idx == len(hist) - 1)
            for rr, key in ((3, "cash"), (4, "nwc"), (5, "ppe"), (6, "other_assets"),
                            (8, "debt"), (9, "minority_interest"), (10, "other_liabilities"), (11, "equity")):
                B[f"{hc}{rr}"] = f"={basecell[key]}" if is_base else h.get(key, 0.0)
                B[f"{hc}{rr}"].font = GREEN if is_base else BLUE
                B[f"{hc}{rr}"].number_format = "#,##0.0"
            B[f"{hc}7"] = f"=SUM({hc}3:{hc}6)"
            B[f"{hc}7"].number_format = "#,##0.0"
            B[f"{hc}12"] = f"=SUM({hc}8:{hc}11)"
            B[f"{hc}12"].number_format = "#,##0.0"
            if use_wc_detail:
                for rr, key in ((15, "ar"), (16, "inventory"), (17, "ap")):
                    B[f"{hc}{rr}"] = f"={basecell[key]}" if is_base else h.get(key, 0.0)
                    B[f"{hc}{rr}"].font = GREEN if is_base else BLUE
                    B[f"{hc}{rr}"].number_format = "#,##0.0"
    else:
        for rr, key in ((3, "cash"), (4, "nwc"), (5, "ppe"), (6, "other_assets"),
                        (8, "debt"), (9, "minority_interest"), (10, "other_liabilities"), (11, "equity")):
            B[f"B{rr}"] = f"={basecell[key]}"
            B[f"B{rr}"].font = GREEN
            B[f"B{rr}"].number_format = "#,##0.0"
        B["B7"] = "=SUM(B3:B6)"
        B["B12"] = "=SUM(B8:B11)"
        if use_wc_detail:
            for rr, key in ((15, "ar"), (16, "inventory"), (17, "ap")):
                B[f"B{rr}"] = f"={basecell[key]}"
                B[f"B{rr}"].font = GREEN
                B[f"B{rr}"].number_format = "#,##0.0"

    for t in range(n):
        c, p = col(t), (col(t - 1) if t else base_col)
        if use_wc_detail:
            B[f"{c}15"] = f"=利润表!{c}{r_rev}*{drv('dso', t)}/365"
            B[f"{c}16"] = f"=利润表!{c}{r_cogs}*{drv('dio', t)}/365"
            B[f"{c}17"] = f"=利润表!{c}{r_cogs}*{drv('dpo', t)}/365"
            for rr in (15, 16, 17):
                B[f"{c}{rr}"].number_format = "#,##0.0"
            nwc_formula = f"={c}15+{c}16-{c}17"
        else:
            nwc_formula = f"=利润表!{c}{r_rev}*{drv('nwc_ratio', t)}"
        f = {
            3: f"=现金流量表!{c}11",
            4: nwc_formula,
            5: f"={p}5+现金流量表!{c}7*-1-利润表!{c}{r_da}",
            6: f"={p}6",
            7: f"=SUM({c}3:{c}6)",
            8: f"={p}8",
            9: f"={p}9",
            10: f"={p}10",
            11: f"={p}11+利润表!{c}{r_ni}+现金流量表!{c}8",
            12: f"=SUM({c}8:{c}11)",
        }
        for rr, fm in f.items():
            B[f"{c}{rr}"] = fm
            B[f"{c}{rr}"].number_format = "#,##0.0"

    # 4. 现金流量表
    C = wb.create_sheet("现金流量表")
    header(C, "现金流量表", include_history=True)
    labels = {3: "净利润", 4: "折旧摊销", 5: "营运资本增加（-）", 6: "经营活动现金流",
              7: "资本开支（-）", 8: "分红（-）", 10: "期初现金", 11: "期末现金"}
    for rr, lab in labels.items():
        C.cell(rr, 1, lab).font = BOLD if rr in (6, 11) else BLACK
    if has_hist:
        for idx, h in enumerate(hist):
            hc = L(2 + idx)
            C[f"{hc}6"] = h.get("cfo", 0.0)
            C[f"{hc}7"] = -abs(h.get("capex", 0.0))
            C[f"{hc}8"] = -abs(h.get("dividends", 0.0))
            C[f"{hc}11"] = h.get("cash", 0.0)
            for rr in (6, 7, 8, 11):
                C[f"{hc}{rr}"].font = BLUE
                C[f"{hc}{rr}"].number_format = "#,##0.0"
    for t in range(n):
        c, p = col(t), (col(t - 1) if t else base_col)
        f = {
            3: f"=利润表!{c}{r_ni}",
            4: f"=利润表!{c}{r_da}",
            5: f"=-(资产负债表!{c}4-资产负债表!{p}4)",
            6: f"=SUM({c}3:{c}5)",
            7: f"=-利润表!{c}{r_rev}*{drv('capex_ratio', t)}",
            8: f"=-MAX({c}3,0)*{prm['分红率']}",
            10: f"=资产负债表!{p}3",
            11: f"={c}10+{c}6+{c}7+{c}8",
        }
        for rr, fm in f.items():
            C[f"{c}{rr}"] = fm
            C[f"{c}{rr}"].number_format = "#,##0.0"

    # 5. DCF (always keeps B12:B20 invariant!)
    D = wb.create_sheet("DCF")
    header(D, "现金流折现估值（FCFF）", include_history=False)
    d_col = lambda t: L(3 + t)
    for rr, lab in {3: "EBIT×(1−税率)", 4: "折旧摊销", 5: "资本开支（-）", 6: "营运资本增加（-）",
                    7: "自由现金流（FCFF）", 8: "折现期（年）", 9: "折现因子", 10: "现值"}.items():
        D.cell(rr, 1, lab).font = BOLD if rr in (7, 10) else BLACK
    for t in range(n):
        dc_c = d_col(t)
        src_c = col(t)
        f = {
            3: f"=利润表!{src_c}{r_ebit}*(1-{drv('tax_rate', t)})",
            4: f"=利润表!{src_c}{r_da}",
            5: f"=现金流量表!{src_c}7",
            6: f"=现金流量表!{src_c}5",
            7: f"=SUM({dc_c}3:{dc_c}6)",
            8: f"={prm['首期折现期（年）']}+{t}",
            9: f"=1/(1+{prm['WACC']})^{dc_c}8",
            10: f"={dc_c}7*{dc_c}9",
        }
        for rr, fm in f.items():
            D[f"{dc_c}{rr}"] = fm
            D[f"{dc_c}{rr}"].number_format = "#,##0.000" if rr == 9 else "#,##0.0"

    last_d, first_d = d_col(n - 1), d_col(0)
    last_src = col(n - 1)
    summ = [
        ("预测期现值合计", f"=SUM({first_d}10:{last_d}10)", "#,##0.00"),
        ("终值（永续增长法）", f"={last_d}7*(1+{prm['永续增长率']})/({prm['WACC']}-{prm['永续增长率']})", "#,##0.00"),
        ("终值现值", f"=B13*{last_d}9", "#,##0.00"),
        ("企业价值（EV）", "=B12+B14", "#,##0.00"),
        ("加：净现金（减：少数股东权益）", f"={basecell['cash']}-{basecell['debt']}-{basecell['minority_interest']}", "#,##0.00"),
        ("股权价值", "=B15+B16", "#,##0.00"),
        ("每股价值", f"=B17/{prm['总股本']}", "#,##0.00"),
        ("终值占企业价值", "=B14/B15", "0.0%"),
        ("隐含退出 EV/EBITDA", f"=IF(利润表!{last_src}{r_ebitda}>0,B13/利润表!{last_src}{r_ebitda},\"N/M\")", "0.0\"x\""),
    ]
    for k, (lab, fm, fmt) in enumerate(summ):
        D.cell(12 + k, 1, lab).font = BOLD if k in (3, 5, 6) else BLACK
        c = D.cell(12 + k, 2, fm)
        c.number_format = fmt
        if k == 6:
            c.font = BOLD

    em = dc.get("exit_ebitda_multiple")
    if em is not None:
        D.column_dimensions["D"].width = 26
        D.column_dimensions["E"].width = 14
        em_rows = [
            (12, "退出倍数法交叉验证（EV/EBITDA）", em, "0.0\"x\"", BLUE),
            (13, "终值（退出倍数法）", f"=利润表!{last_src}{r_ebitda}*E12", "#,##0.00", BLACK),
            (14, "终值现值", f"=E13*{last_d}9", "#,##0.00", BLACK),
            (15, "企业价值（退出倍数法）", "=B12+E14", "#,##0.00", BOLD),
            (16, "股权价值（退出倍数法）", "=E15+B16", "#,##0.00", BOLD),
            (17, "每股价值（退出倍数法）", f"=E16/{prm['总股本']}", "#,##0.00", BOLD),
            (18, "终值占企业价值", "=E14/E15", "0.0%", BLACK),
            (19, "隐含永续增长率", f"=(E13*{prm['WACC']}-{last_d}7)/(E13+{last_d}7)", "0.00%", BLACK),
        ]
        for rr, lab, val, fmt, fnt in em_rows:
            D.cell(rr, 4, lab).font = BOLD if rr in (12, 17) else BLACK
            c = D.cell(rr, 5, val)
            c.font = fnt
            c.number_format = fmt

    wg, gg = dc.get("wacc_grid", [dc["wacc"]]), dc.get("g_grid", [dc["g"]])
    D.cell(22, 1, "每股价值敏感性：WACC（行）× 永续增长率（列）").font = BOLD
    for j, g in enumerate(gg):
        c = D.cell(23, 2 + j, g)
        c.font = BLUE
        c.number_format = "0.0%"
        c.fill = HDR
    for i, w in enumerate(wg):
        c = D.cell(24 + i, 1, w)
        c.font = BLUE
        c.number_format = "0.00%"
        c.fill = HDR
        for j in range(len(gg)):
            gc, wc = f"{L(2 + j)}$23", f"$A{24 + i}"
            fm = (f"=(SUMPRODUCT({first_d}7:{last_d}7,1/(1+{wc})^{first_d}8:{last_d}8)"
                  f"+{last_d}7*(1+{gc})/({wc}-{gc})/(1+{wc})^{last_d}8+B16)/{prm['总股本']}")
            D.cell(24 + i, 2 + j, fm).number_format = "#,##0.0"

    # Optional 财务比率 sheet (when history or segments present)
    if has_hist or use_segs:
        R = wb.create_sheet("财务比率")
        header(R, f"{inp['company']}：关键盈利、回报与现金流比率", include_history=True)
        ratio_rows = [
            (3, "收入增速", "0.0%"),
            (4, "毛利率", "0.0%"),
            (5, "研发费用率" if granular else "期间费用率", "0.0%"),
            (6, "EBIT 利润率", "0.0%"),
            (7, "EBITDA 利润率", "0.0%"),
            (8, "净利率", "0.0%"),
            (9, "ROE（净资产收益率）", "0.0%"),
            (10, "ROIC（投入资本回报率）", "0.0%"),
            (11, "经营现金流 / 净利润", "0.00"),
            (12, "FCFF / EBITDA（预测期）", "0.0%"),
        ]
        for rr, lab, _ in ratio_rows:
            R.cell(rr, 1, lab).font = BOLD if rr in (4, 8, 9, 10) else BLACK
        all_cols = [L(2 + idx) for idx in range(hist_cols)] + [col(t) for t in range(n)]
        for i_c, cc in enumerate(all_cols):
            prev_c = all_cols[i_c - 1] if i_c > 0 else None
            R[f"{cc}3"] = f"=IFERROR(利润表!{cc}{r_rev}/利润表!{prev_c}{r_rev}-1,\"—\")" if prev_c else "—"
            R[f"{cc}4"] = f"=IFERROR(利润表!{cc}{r_gp}/利润表!{cc}{r_rev},0)"
            R[f"{cc}5"] = f"=IFERROR(利润表!{cc}{r_rd if granular else r_opex}/利润表!{cc}{r_rev},0)"
            R[f"{cc}6"] = f"=IFERROR(利润表!{cc}{r_ebit}/利润表!{cc}{r_rev},0)"
            R[f"{cc}7"] = f"=IFERROR(利润表!{cc}{r_ebitda}/利润表!{cc}{r_rev},0)"
            R[f"{cc}8"] = f"=IFERROR(利润表!{cc}{r_ni}/利润表!{cc}{r_rev},0)"
            R[f"{cc}9"] = f"=IFERROR(利润表!{cc}{r_ni}/资产负债表!{cc}11,0)"
            R[f"{cc}10"] = f"=IFERROR(利润表!{cc}{r_ebit}*(1-IF(利润表!{cc}{r_pbt}>0,利润表!{cc}{r_tax}/利润表!{cc}{r_pbt},0.15))/(资产负债表!{cc}8+资产负债表!{cc}9+资产负债表!{cc}11-资产负债表!{cc}3),0)"
            R[f"{cc}11"] = f"=IF(利润表!{cc}{r_ni}>0,现金流量表!{cc}6/利润表!{cc}{r_ni},\"N/M\")"
            if i_c >= hist_cols:
                dc_c = d_col(i_c - hist_cols)
                R[f"{cc}12"] = f"=IF(利润表!{cc}{r_ebitda}>0,DCF!{dc_c}7/利润表!{cc}{r_ebitda},\"N/M\")"
            else:
                R[f"{cc}12"] = "—"
            for rr, _, fmt in ratio_rows:
                R[f"{cc}{rr}"].number_format = fmt

    # 6. 检查
    K = wb.create_sheet("检查")
    header(K, "模型检查（应全部为0）", include_history=False)
    k_col = lambda t: L(3 + t)
    for rr, lab in {3: "资产−负债与权益", 4: "期末现金−资产负债表现金"}.items():
        K.cell(rr, 1, lab)
    for t in range(n):
        kc = k_col(t)
        sc = col(t)
        K[f"{kc}3"] = f"=ROUND(资产负债表!{sc}7-资产负债表!{sc}12,6)"
        K[f"{kc}4"] = f"=ROUND(现金流量表!{sc}11-资产负债表!{sc}3,6)"
        for rr in (3, 4):
            K[f"{kc}{rr}"].fill = CHK
    K["A6"] = "全部通过"
    K["B6"] = f'=IF(AND(SUMPRODUCT(ABS(C3:{k_col(n - 1)}4))=0),"是","否")'
    for ws in wb.worksheets:
        ws.freeze_panes = "B3"
    wb.save(path)


# ---------- Excel recalculation & formula audit (Windows Excel COM) ----------
def recalc_excel(path: Path, expected_per_share: float | None = None) -> dict:
    import subprocess
    ps = (
        "$ErrorActionPreference='Stop';"
        f"$p = (Resolve-Path '{path.resolve()}').Path;"
        "$xl = New-Object -ComObject Excel.Application;"
        "$xl.Visible = $false; $xl.DisplayAlerts = $false;"
        "try { $wb = $xl.Workbooks.Open($p); $xl.CalculateFullRebuild(); $wb.Save(); $wb.Close($false) }"
        "finally { $xl.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null }"
    )
    proc = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, timeout=60)
    if proc.returncode != 0:
        return {"ok": False, "error": (proc.stderr or proc.stdout).strip()[:300]}

    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    excel_errors = []
    ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!")
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and any(tok in cell.value for tok in ERR_TOKENS):
                    excel_errors.append(f"{ws.title}!{cell.coordinate}={cell.value}")
    check_pass = wb["检查"]["B6"].value
    xl_ps = wb["DCF"]["B18"].value
    parity_gap = abs(float(xl_ps) - expected_per_share) if (xl_ps is not None and expected_per_share is not None) else None
    ok = (not excel_errors) and (check_pass == "是") and (parity_gap is None or parity_gap <= 0.02)
    return {
        "ok": ok,
        "excel_errors": excel_errors,
        "check_sheet_pass": check_pass,
        "excel_per_share": round(float(xl_ps), 4) if xl_ps is not None else None,
        "parity_gap": round(parity_gap, 6) if parity_gap is not None else None,
    }


# ---------- Auto-bridge to S1 (model-map.json) and S3 (valuation-inputs.draft.json) ----------
def emit_bridge(inp: dict, results: dict[str, dict], xlsx_path: Path, support_dir: Path) -> dict[str, str]:
    support_dir.mkdir(parents=True, exist_ok=True)
    base = results["中性"]
    dc = inp["dcf"]
    b = inp["base"]
    wb_rel = xlsx_path.name if xlsx_path.parent.resolve() == support_dir.resolve() else str(xlsx_path)

    n_drv = len(drivers(inp))
    params_header_row = 6 + n_drv * 6
    shares_row = params_header_row + 3

    model_map = {
        "workbook": wb_rel,
        "metadata": {
            "company": inp["company"],
            "ts_code": inp.get("ts_code", ""),
            "valuation_method": "DCF（FCFF）",
            "currency": inp.get("currency", "CNY"),
            "unit": inp.get("unit", "百万元"),
            "generated_by": "model_builder.py",
        },
        "required_fields": ["value_per_share", "equity_value", "diluted_shares"],
        "fields": [
            {"id": "value_per_share", "sheet": "DCF", "cell": "B18", "label": "DCF每股价值", "required": True},
            {"id": "equity_value", "sheet": "DCF", "cell": "B17", "label": "DCF股权价值", "required": True},
            {"id": "enterprise_value", "sheet": "DCF", "cell": "B15", "label": "DCF企业价值"},
            {"id": "tv_share", "sheet": "DCF", "cell": "B19", "label": "终值占企业价值"},
            {"id": "diluted_shares", "sheet": "假设", "cell": f"B{shares_row}", "label": "总股本", "required": True},
        ],
    }
    map_path = support_dir / "model-map.json"
    map_path.write_text(json.dumps(model_map, ensure_ascii=False, indent=2), encoding="utf-8")

    cross_checks = []
    if "悲观" in results and "乐观" in results:
        cross_checks.append({
            "method": "情景分析（DCF）",
            "key": "scenario",
            "calc": "scenario",
            "bear": round(results["悲观"]["per_share"], 2),
            "base": round(base["per_share"], 2),
            "bull": round(results["乐观"]["per_share"], 2),
            "basis": "收入增速±3pp、毛利率±1.5pp、费用率∓0.5pp 情景测算",
        })
    em_chk = base.get("exit_multiple_check")
    if em_chk:
        cross_checks.append({
            "method": f"退出倍数法（EV/EBITDA {em_chk['multiple']:.1f}x）",
            "key": "exit_multiple",
            "calc": "manual",
            "low": round(em_chk["per_share"] * 0.9, 2),
            "base": round(em_chk["per_share"], 2),
            "high": round(em_chk["per_share"] * 1.1, 2),
            "basis": f"末年EBITDA × {em_chk['multiple']:.1f}x 折现（隐含永续增长率 {em_chk['implied_g']:.2%}）"
            if em_chk.get("implied_g") is not None else f"末年EBITDA × {em_chk['multiple']:.1f}x 折现",
        })

    w0, g0 = round(base["wacc"], 4), round(base["g"], 4)
    val_inputs = {
        "price": dc.get("price") or round(base["per_share"], 2),
        "shares": dc["shares"],
        "net_cash": round(b["cash"] - b.get("debt", 0.0), 2),
        "unit": inp.get("unit", "百万元"),
        "primary": {
            "method": "DCF（FCFF）",
            "key": "dcf",
            "calc": "dcf",
            "label": f"DCF主方法（WACC {w0:.2%}，g {g0:.1%}）",
            "reason": "基于分业务收入拆解、细分期间费用与自由现金流折现模型测算公司长期内在价值（请结合研究底稿补充具体理由）。",
            "model_value": round(base["per_share"], 2),
            "fcf": [round(x, 2) for x in base["fcff"]],
            "periods": base["periods"],
            "minority": round(b.get("minority_interest", 0.0), 2),
            "wacc": w0,
            "g": g0,
            "wacc_range": [round(max(w0 - 0.005, g0 + 0.01), 4), w0, round(w0 + 0.005, 4)],
            "g_range": [round(max(g0 - 0.005, 0.005), 4), g0, round(min(g0 + 0.005, w0 - 0.01), 4)],
            "risk_free": (dc.get("wacc_build") or {}).get("rf", 0.022),
            "adjustments": [],
        },
        "cross_checks": cross_checks,
        "acknowledge": [],
    }
    val_path = support_dir / "valuation-inputs.draft.json"
    val_path.write_text(json.dumps(val_inputs, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"model_map": str(map_path), "valuation_inputs_draft": str(val_path)}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("inputs", type=Path)
    ap.add_argument("--out", type=Path, required=True)
    ap.add_argument("--json", type=Path)
    ap.add_argument("--recalc", action="store_true", help="Recalculate formulas via Excel COM (Windows) and verify parity")
    ap.add_argument("--emit-bridge", type=Path, help="Emit model-map.json and valuation-inputs.draft.json into this directory")
    a = ap.parse_args(argv)
    inp = json.loads(a.inputs.read_text(encoding="utf-8-sig"))
    if a.out.exists():
        raise SystemExit(f"{a.out} 已存在；模型文件不覆盖，请换文件名")
    write_xlsx(inp, a.out)
    res = {s: compute(inp, s) for s in SCEN if s in inp["scenarios"] or s == "中性"}
    checks = validate_model(inp, res)
    recalc_res = recalc_excel(a.out, res["中性"]["per_share"]) if a.recalc else None
    bridge = emit_bridge(inp, res, a.out, a.emit_bridge) if a.emit_bridge else None

    if a.json:
        payload = {"scenarios": res, "checks": checks}
        if recalc_res is not None:
            payload["recalc"] = recalc_res
        if bridge is not None:
            payload["bridge"] = bridge
        a.json.write_text(json.dumps(payload, ensure_ascii=False, indent=1), encoding="utf-8")

    base = res["中性"]
    bal = max(abs(x - y) for x, y in zip(base["assets"], base["liab_equity"]))
    summary: dict[str, Any] = {
        "per_share": {k: round(v["per_share"], 2) for k, v in res.items()},
        "wacc": round(base["wacc"], 4),
        "tv_share": round(base["tv_share"], 3),
        "implied_exit_ebitda": round(base["implied_exit_ebitda"], 1) if base.get("implied_exit_ebitda") else None,
        "balance_gap": round(bal, 6),
        "checks": checks,
    }
    if recalc_res is not None:
        summary["recalc"] = recalc_res
    if bridge is not None:
        summary["bridge"] = bridge
    print(json.dumps(summary, ensure_ascii=False))
    if any(c["level"] == "error" for c in checks):
        return 2
    if recalc_res is not None and not recalc_res["ok"]:
        return 3
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
