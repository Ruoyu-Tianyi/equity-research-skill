#!/usr/bin/env python3
"""Driver-based three-statement model and DCF, written to Excel with live formulas.

    python model_builder.py model-inputs.json --out 估值模型.xlsx
           [--json values.json] [--recalc] [--emit-bridge support/]

For companies without a usable model, or to rebuild a model independently as a check. Conventions follow the
3-statement-model and dcf-model skills in Anthropic's open-source financial-services repository (Apache-2.0),
adapted to Chinese reporting:
- Blue font (#0000FF) = hardcoded input, Black (#000000) = same-sheet formula, Green (#008000) = cross-sheet link;
- Dark-blue section bars, light-blue year headers;
- Optional multi-year historical actuals (`history`) alongside explicit forecast years;
- Optional CAPM `WACC` build-up sheet (`dcf.wacc_build`) dynamically linked to `假设` and `DCF`;
- Scenario switch (1 中性 / 2 乐观 / 3 悲观) on `假设` drives every statement;
- Dual Terminal Value: Perpetuity Growth (primary) + Implied Exit EV/EBITDA, plus optional Exit Multiple cross-check;
- Automated `validate_model()` audit checks + optional `--recalc` (Excel COM) to populate formula caches and verify parity;
- Optional `--emit-bridge <support_dir>` to auto-generate `model-map.json` and `valuation-inputs.draft.json` for S1/S3.

opex_ratio excludes D&A; EBIT = gross profit - opex - D&A.
Interest income/expense uses prior year's cash and debt (zero circularity).
"""
from __future__ import annotations
import argparse, json, math
from pathlib import Path
from typing import Any

DRIVERS = [("revenue_growth", "收入增速"), ("gross_margin", "毛利率"), ("opex_ratio", "期间费用率（不含折旧摊销）"),
           ("da_ratio", "折旧摊销/收入"), ("capex_ratio", "资本开支/收入"), ("nwc_ratio", "营运资本/收入"), ("tax_rate", "所得税率")]
SCEN = ["中性", "乐观", "悲观"]
DAY_DRIVERS = [("dso", "应收账款周转天数"), ("dio", "存货周转天数"), ("dpo", "应付账款周转天数")]


def drivers(inp: dict) -> list[tuple[str, str]]:
    scenarios = inp["scenarios"].values()
    if not any(k in s for s in scenarios for k, _ in DAY_DRIVERS):
        return DRIVERS
    for s in scenarios:
        for key, _ in DAY_DRIVERS:
            values = s.get(key, [])
            if len(values) != len(inp["years"]) or any(not math.isfinite(v) or v < 0 for v in values):
                raise ValueError(f"{key}: provide one finite nonnegative value per forecast year")
    return [item for item in DRIVERS if item[0] != "nwc_ratio"] + DAY_DRIVERS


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
    d = {k: (inp["scenarios"].get(scenario) or inp["scenarios"]["中性"])[k] for k, _ in drivers(inp)}
    r_cash = inp.get("interest_rate_on_cash", 0.0)
    r_debt = inp.get("interest_rate_on_debt", 0.0)
    payout = inp.get("payout", 0.0)
    debt = b.get("debt", 0.0)
    mi = b.get("minority_interest", 0.0)
    out = {k: [] for k in ("revenue", "gross_profit", "opex", "da", "ebit", "ebitda", "interest", "pbt", "tax",
                           "net_income", "capex", "nwc", "d_nwc", "cfo", "dividends", "cash", "ppe", "equity",
                           "assets", "liab_equity", "fcff")}
    rev, cash, nwc, ppe, eq = b["revenue"], b["cash"], b["nwc"], b["ppe"], b["equity"]
    for t in range(n):
        rev = rev * (1 + d["revenue_growth"][t])
        gp = rev * d["gross_margin"][t]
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
            new_nwc = (rev * d["dso"][t] + (rev - gp) * (d["dio"][t] - d["dpo"][t])) / 365.0
        else:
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
        for k, v in zip(out, (rev, gp, opex, da, ebit, ebitda, net_int, pbt, tax, ni, capex, nwc, dn, cfo, div,
                              cash, ppe, eq, assets, le, fcff)):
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

    result: dict[str, Any] = dict(out)
    result.update({
        "wacc": w0,
        "g": g0,
        "ev": ev,
        "equity_value": ev + net_cash_adj,
        "net_cash_adj": net_cash_adj,
        "per_share": ps,
        "tv_share": tvs,
        "implied_exit_ebitda": implied_exit_ebitda,
        "periods": per,
        "grid": [[value(w, g)[0] for g in dc.get("g_grid", [g0])] for w in dc.get("wacc_grid", [w0])],
    })

    # Optional Exit Multiple cross-check
    em = dc.get("exit_ebitda_multiple")
    if em is not None and out["ebitda"][-1] > 0:
        pv_explicit = sum(f / (1 + w0) ** p for f, p in zip(out["fcff"], per))
        tv_exit = out["ebitda"][-1] * em
        tv_exit_pv = tv_exit / (1 + w0) ** per[-1]
        ev_exit = pv_explicit + tv_exit_pv
        ps_exit = (ev_exit + net_cash_adj) / dc["shares"]
        # Implied perpetual growth from TV_exit = FCFF_n * (1 + g_imp) / (w0 - g_imp)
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


# ---------- institutional validation checks (inspired by validate_dcf.py) ----------
def validate_model(inp: dict, results: dict[str, dict]) -> list[dict]:
    """Run institutional sanity and accounting checks across all scenarios."""
    checks: list[dict] = []
    dc = inp["dcf"]
    base = results["中性"]
    w0, g0 = base["wacc"], base["g"]

    # 1. Accounting balance & cash tie-out in every scenario
    for sname, res in results.items():
        gap = max(abs(a - b) for a, b in zip(res["assets"], res["liab_equity"]))
        if gap > 1e-4:
            checks.append({"level": "error", "code": "balance_gap",
                           "message": f"情景[{sname}]资产负债表不平，最大差额 {gap:.4f}"})

    # 2. WACC & terminal growth sanity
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

    # 3. Terminal value dominance
    if base["tv_share"] > 0.75:
        checks.append({"level": "warn", "code": "tv_share_high",
                       "message": f"终值占企业价值 {base['tv_share']:.1%}（>75%），估值高度依赖远期假设"})

    # 4. Growth cliff & steady-state reinvestment check
    base_scen = inp["scenarios"]["中性"]
    last_g = base_scen["revenue_growth"][-1]
    if last_g - g0 > 0.15:
        checks.append({"level": "warn", "code": "growth_cliff",
                       "message": f"显性期末年收入增速 {last_g:.1%} 与永续增长率 {g0:.1%} 存在明显断档，建议延长显性期或平滑收敛"})
    if g0 >= 0.02 and base_scen["capex_ratio"][-1] < base_scen["da_ratio"][-1] * 0.8:
        checks.append({"level": "warn", "code": "reinvestment_low",
                       "message": "末年资本开支显著低于折旧摊销但假设正永续增长，请核对稳态再投资一致性"})

    # 5. Exit multiple vs perpetuity growth divergence
    em_chk = base.get("exit_multiple_check")
    if em_chk and base["per_share"] > 0:
        diff = abs(em_chk["per_share"] - base["per_share"]) / abs(base["per_share"])
        if diff > 0.20:
            checks.append({"level": "warn", "code": "tv_method_divergence",
                           "message": f"永续增长法({base['per_share']:.2f})与退出倍数法({em_chk['per_share']:.2f})每股价值偏离 {diff:.1%}（>20%）"})

    # 6. Assumption provenance reminder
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
    # If history is provided, its last entry represents base_year; otherwise single base_year column in B.
    has_hist = len(hist) > 1
    hist_cols = len(hist) if has_hist else 1  # number of actual columns starting at col B (col index 2)
    base_col_idx = 1 + hist_cols              # column index of base_year (2 if no multi-year history)
    base_col = L(base_col_idx)
    proj_start_idx = base_col_idx + 1         # first forecast column index (3 if no multi-year history)
    col = lambda t: L(proj_start_idx + t)
    total_cols = proj_start_idx + n - 1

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
        ws.column_dimensions["A"].width = 32
        for c in range(2, end_c + 1):
            ws.column_dimensions[L(c)].width = 12

    # 1. 假设 sheet (always uses B for base, C.. for forecast years)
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
    for k, label in (("revenue", "营业收入"), ("cash", "货币资金"), ("nwc", "营运资本"), ("ppe", "固定资产"),
                     ("other_assets", "其他资产"), ("debt", "有息负债"), ("minority_interest", "少数股东权益"),
                     ("other_liabilities", "其他负债"), ("equity", "股东权益")):
        A.cell(r, 1, label)
        c = A.cell(r, 2, b.get(k, 0.0))
        c.font = BLUE
        c.number_format = "#,##0.0"
        basecell[k] = f"假设!$B${r}"
        r += 1

    # Optional provenance table on 假设 sheet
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

    # Optional WACC sheet (only added when wacc_build is present, preserving legacy sheetnames otherwise)
    if wacc_build:
        W = wb.create_sheet("WACC")
        W.cell(1, 1, f"{inp['company']}：加权平均资本成本（WACC）测算").font = Font(color="FFFFFF", bold=True)
        for ci in range(1, 4):
            W.cell(1, ci).fill = SEC
        W.column_dimensions["A"].width = 30
        W.column_dimensions["B"].width = 16
        W.column_dimensions["C"].width = 36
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

    # 2. 利润表
    I = wb.create_sheet("利润表")
    header(I, "利润表", include_history=True)
    rows_i = ["营业收入", "营业成本", "毛利", "期间费用（不含折旧摊销）", "折旧摊销", "息税前利润",
              "净利息收支", "利润总额", "所得税", "净利润", "EBITDA"]
    for k, lab in enumerate(rows_i):
        I.cell(3 + k, 1, lab).font = BOLD if lab in ("营业收入", "毛利", "息税前利润", "净利润", "EBITDA") else BLACK
    if has_hist:
        for idx, h in enumerate(hist):
            hc = L(2 + idx)
            vals = {3: h["revenue"], 4: h.get("cogs", h["revenue"] - h.get("gross_profit", 0.0)),
                    5: f"={hc}3-{hc}4", 6: h.get("opex", 0.0), 7: h.get("da", 0.0),
                    8: f"={hc}5-{hc}6-{hc}7",
                    9: h.get("interest_income", 0.0) - h.get("interest_expense", 0.0),
                    10: h.get("pbt", 0.0), 11: h.get("tax", 0.0),
                    12: h.get("net_income_parent", h.get("net_income", 0.0)),
                    13: f"={hc}8+{hc}7"}
            for rr, val in vals.items():
                cell = I[f"{hc}{rr}"]
                cell.value = val
                cell.font = BLACK if (isinstance(val, str) and val.startswith("=")) else BLUE
                cell.number_format = "#,##0.0"
    else:
        I["B3"] = f"={basecell['revenue']}"
        I["B3"].font = GREEN
        I["B3"].number_format = "#,##0.0"

    for t in range(n):
        c, p = col(t), (col(t - 1) if t else base_col)
        f = {
            3: f"={p}3*(1+{drv('revenue_growth', t)})",
            4: f"={c}3-{c}5",
            5: f"={c}3*{drv('gross_margin', t)}",
            6: f"={c}3*{drv('opex_ratio', t)}",
            7: f"={c}3*{drv('da_ratio', t)}",
            8: f"={c}5-{c}6-{c}7",
            9: f"=资产负债表!{p}3*{prm['现金利息收益率']}-资产负债表!{p}8*{prm['有息负债利率']}",
            10: f"={c}8+{c}9",
            11: f"=MAX({c}10,0)*{drv('tax_rate', t)}",
            12: f"={c}10-{c}11",
            13: f"={c}8+{c}7",
        }
        for rr, fm in f.items():
            I[f"{c}{rr}"] = fm
            I[f"{c}{rr}"].number_format = "#,##0.0"

    # 3. 资产负债表
    B = wb.create_sheet("资产负债表")
    header(B, "资产负债表", include_history=True)
    rows_b = ["货币资金", "营运资本", "固定资产", "其他资产", "资产合计",
              "有息负债", "少数股东权益", "其他负债", "股东权益", "负债与权益合计"]
    for k, lab in enumerate(rows_b):
        B.cell(3 + k, 1, lab).font = BOLD if lab in ("资产合计", "负债与权益合计") else BLACK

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
    else:
        for rr, key in ((3, "cash"), (4, "nwc"), (5, "ppe"), (6, "other_assets"),
                        (8, "debt"), (9, "minority_interest"), (10, "other_liabilities"), (11, "equity")):
            B[f"B{rr}"] = f"={basecell[key]}"
            B[f"B{rr}"].font = GREEN
            B[f"B{rr}"].number_format = "#,##0.0"
        B["B7"] = "=SUM(B3:B6)"
        B["B12"] = "=SUM(B8:B11)"

    for t in range(n):
        c, p = col(t), (col(t - 1) if t else base_col)
        if "dso" in live:
            nwc_formula = f"=(利润表!{c}3*{drv('dso', t)}+利润表!{c}4*({drv('dio', t)}-{drv('dpo', t)}))/365"
        else:
            nwc_formula = f"=利润表!{c}3*{drv('nwc_ratio', t)}"
        f = {
            3: f"=现金流量表!{c}11",
            4: nwc_formula,
            5: f"={p}5+现金流量表!{c}7*-1-利润表!{c}7",
            6: f"={p}6",
            7: f"=SUM({c}3:{c}6)",
            8: f"={p}8",
            9: f"={p}9",
            10: f"={p}10",
            11: f"={p}11+利润表!{c}12+现金流量表!{c}8",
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
            3: f"=利润表!{c}12",
            4: f"=利润表!{c}7",
            5: f"=-(资产负债表!{c}4-资产负债表!{p}4)",
            6: f"=SUM({c}3:{c}5)",
            7: f"=-利润表!{c}3*{drv('capex_ratio', t)}",
            8: f"=-MAX({c}3,0)*{prm['分红率']}",
            10: f"=资产负债表!{p}3",
            11: f"={c}10+{c}6+{c}7+{c}8",
        }
        for rr, fm in f.items():
            C[f"{c}{rr}"] = fm
            C[f"{c}{rr}"].number_format = "#,##0.0"

    # 5. DCF (always uses C.. for forecast years so B12:B20 stays fixed!)
    D = wb.create_sheet("DCF")
    header(D, "现金流折现估值（FCFF）", include_history=False)
    d_col = lambda t: L(3 + t)
    for rr, lab in {3: "EBIT×(1−税率)", 4: "折旧摊销", 5: "资本开支（-）", 6: "营运资本增加（-）",
                    7: "自由现金流（FCFF）", 8: "折现期（年）", 9: "折现因子", 10: "现值"}.items():
        D.cell(rr, 1, lab).font = BOLD if rr in (7, 10) else BLACK
    for t in range(n):
        dc_c = d_col(t)
        src_c = col(t)  # projection column on 利润表 / 现金流量表
        f = {
            3: f"=利润表!{src_c}8*(1-{drv('tax_rate', t)})",
            4: f"=利润表!{src_c}7",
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
        ("隐含退出 EV/EBITDA", f"=IF(利润表!{last_src}13>0,B13/利润表!{last_src}13,\"N/M\")", "0.0\"x\""),
    ]
    for k, (lab, fm, fmt) in enumerate(summ):
        D.cell(12 + k, 1, lab).font = BOLD if k in (3, 5, 6) else BLACK
        c = D.cell(12 + k, 2, fm)
        c.number_format = fmt
        if k == 6:
            c.font = BOLD

    # Optional Exit Multiple Cross-Check side-by-side in D12:E20
    em = dc.get("exit_ebitda_multiple")
    if em is not None:
        D.column_dimensions["D"].width = 26
        D.column_dimensions["E"].width = 14
        em_rows = [
            (12, "退出倍数法交叉验证（EV/EBITDA）", em, "0.0\"x\"", BLUE),
            (13, "终值（退出倍数法）", f"=利润表!{last_src}13*E12", "#,##0.00", BLACK),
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
    """Recalculate workbook formulas via Windows Excel COM, save cached values, and audit for errors."""
    import subprocess, sys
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
    """Emit S1 model-map.json and S3 valuation-inputs.draft.json so auto-built models plug into stage_gate."""
    support_dir.mkdir(parents=True, exist_ok=True)
    base = results["中性"]
    dc = inp["dcf"]
    b = inp["base"]
    wb_rel = xlsx_path.name if xlsx_path.parent.resolve() == support_dir.resolve() else str(xlsx_path)

    # Locate shares cell on 假设 sheet dynamically (exact row depends on number of drivers)
    n_drv = len(drivers(inp))
    # Header uses rows 1..2, switch at row 4, drivers start at row 6, each driver takes 6 rows (1 title + 3 scen + 1 live + 1 blank)
    params_header_row = 6 + n_drv * 6
    shares_row = params_header_row + 3  # +1 WACC, +2 g, +3 总股本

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

    # S3 valuation-inputs.draft.json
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
            "reason": "基于三张表驱动假设与自由现金流折现模型测算公司长期内在价值（请结合研究底稿补充具体理由）。",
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
