#!/usr/bin/env python3
"""Fetch & normalize historical financials and seed assumption-tracked model-inputs.json.

    python fetch_financials.py 688521.SH --end 20261126 --out support/model-inputs.json
           [--years 5] [--forecast-years 5] [--consensus support/consensus.json]
           [--overrides support/overrides.json] [--raw-out support/financials-raw.json]
           [--rf 0.022] [--erp 0.055] [--g 0.03] [--benchmark 000300.SH]

    # Offline / Hong Kong / Wind-iFinD export mode (no Tushare call):
    python fetch_financials.py --from-json raw-financials.json --out support/model-inputs.json

Conventions:
- Cutoff-strict: Tushare calls filter by announcement date (f_ann_date / ann_date <= --end)
  and trade_date <= --end so historical backtests never leak future filings.
- Standardized CAS (中国企业会计准则) mapping in 百万元 (RMB millions).
- Transparent CAPM WACC build-up: OLS raw beta vs benchmark + Blume adjustment (0.67*raw + 0.33),
  pre-tax cost of debt from historical interest expense / debt (floored/capped sensibly).
- Explicit provenance ledger (`assumptions_meta`): every seeded driver is tagged as
  `fact`, `consensus`, `ai_estimate`, or `user_override`.
"""
from __future__ import annotations
import argparse, datetime as dt, json, math, statistics as st
from pathlib import Path
from typing import Any


def _num(x: Any, default: float = 0.0) -> float:
    try:
        v = float(x)
        return default if (v != v or not math.isfinite(v)) else v
    except (TypeError, ValueError):
        return default


def _clamp(v: float, lo: float, hi: float) -> float:
    return max(lo, min(hi, v))


def _median(vals: list[float], default: float) -> float:
    xs = [v for v in vals if v is not None and math.isfinite(v)]
    return float(st.median(xs)) if xs else default


def _latest_annual_rows(df, end: str, max_years: int):
    """Filter Tushare financial dataframe to annual (1231) reports announced on or before `end`."""
    if df is None or df.empty:
        return {}
    df = df.copy()
    if "end_date" not in df.columns:
        return {}
    df = df[df["end_date"].astype(str).str.endswith("1231")]
    ann_col = "f_ann_date" if "f_ann_date" in df.columns else ("ann_date" if "ann_date" in df.columns else None)
    if ann_col:
        # Keep rows where announcement date is known and <= cutoff, or fallback to end_date < cutoff year
        df[ann_col] = df[ann_col].fillna("").astype(str)
        df = df[(df[ann_col] != "") & (df[ann_col] <= end)]
    else:
        df = df[df["end_date"].astype(str) <= end]
    if "report_type" in df.columns:
        merged = df[df["report_type"].astype(str) == "1"]
        if not merged.empty:
            df = merged
    sort_cols = [c for c in ("end_date", ann_col, "update_flag") if c and c in df.columns]
    df = df.sort_values(sort_cols)
    by_year = {}
    for _, row in df.iterrows():
        yr = str(row["end_date"])[:4]
        by_year[yr] = row.to_dict()
    years = sorted(by_year.keys())[-max_years:]
    return {y: by_year[y] for y in years}


def compute_beta(stock_closes: list[float], bench_closes: list[float]) -> tuple[float, float, int]:
    """Compute OLS raw beta and Blume-adjusted beta from aligned daily close series."""
    rs, rb = [], []
    for i in range(1, min(len(stock_closes), len(bench_closes))):
        s0, s1 = stock_closes[i - 1], stock_closes[i]
        b0, b1 = bench_closes[i - 1], bench_closes[i]
        if s0 and s1 and b0 and b1 and s0 > 0 and b0 > 0:
            rs.append(s1 / s0 - 1.0)
            rb.append(b1 / b0 - 1.0)
    n = len(rs)
    if n < 30:
        return 1.0, 1.0, n
    ms, mb = sum(rs) / n, sum(rb) / n
    cov = sum((x - ms) * (y - mb) for x, y in zip(rs, rb))
    var = sum((y - mb) ** 2 for y in rb)
    if var <= 1e-12:
        return 1.0, 1.0, n
    raw = _clamp(cov / var, 0.3, 2.5)
    adj = 0.67 * raw + 0.33 * 1.0
    return round(raw, 3), round(adj, 3), n


def fetch_from_tushare(ts_code: str, end: str, max_years: int = 5, benchmark: str = "000300.SH") -> dict:
    """Pull cutoff-strict annual statements, market snapshot, and 1Y beta inputs from Tushare Pro."""
    import tushare as ts
    from fetch_market_data import token

    pro = ts.pro_api(token())
    end_dt = dt.datetime.strptime(end, "%Y%m%d").date()
    start_fin = f"{end_dt.year - max_years - 2}0101"

    basic_info = pro.stock_basic(ts_code=ts_code, fields="ts_code,name,industry,list_date")
    company = basic_info.iloc[0]["name"] if (basic_info is not None and len(basic_info)) else ts_code
    industry = basic_info.iloc[0]["industry"] if (basic_info is not None and len(basic_info)) else ""

    inc = _latest_annual_rows(pro.income(ts_code=ts_code, start_date=start_fin, end_date=end), end, max_years)
    bs = _latest_annual_rows(pro.balancesheet(ts_code=ts_code, start_date=start_fin, end_date=end), end, max_years)
    cf = _latest_annual_rows(pro.cashflow(ts_code=ts_code, start_date=start_fin, end_date=end), end, max_years)

    years = sorted(set(inc) & set(bs))
    if not years:
        raise SystemExit(f"{ts_code} 在截止日 {end} 前未获取到年度利润表与资产负债表")

    # Market snapshot (price, market cap, shares)
    mkt_start = (end_dt - dt.timedelta(days=20)).strftime("%Y%m%d")
    db = pro.daily_basic(ts_code=ts_code, start_date=mkt_start, end_date=end,
                         fields="trade_date,close,total_mv,total_share").sort_values("trade_date")
    if db.empty:
        raise SystemExit(f"{ts_code} 在 {mkt_start}–{end} 无 daily_basic 数据")
    last_db = db.iloc[-1]
    price = _num(last_db["close"])
    # total_mv is in 万元 -> 百万元 = / 100; total_share is in 万股 -> 百万股 = / 100
    market_cap = _num(last_db["total_mv"]) / 100.0
    shares = _num(last_db["total_share"]) / 100.0
    trade_date = str(last_db["trade_date"])

    # 1Y daily returns for beta
    beta_start = (end_dt - dt.timedelta(days=380)).strftime("%Y%m%d")
    sd = pro.daily(ts_code=ts_code, start_date=beta_start, end_date=end, fields="trade_date,close").sort_values("trade_date")
    bd = pro.index_daily(ts_code=benchmark, start_date=beta_start, end_date=end, fields="trade_date,close").sort_values("trade_date")
    bmap = dict(zip(bd["trade_date"], bd["close"])) if (bd is not None and len(bd)) else {}
    sc, bc = [], []
    if sd is not None and len(sd):
        for _, r in sd.iterrows():
            if r["trade_date"] in bmap:
                sc.append(_num(r["close"]))
                bc.append(_num(bmap[r["trade_date"]]))
    beta_raw, beta_adj, beta_n = compute_beta(sc, bc)

    scale = 1e6  # Tushare financial statements are in 元 -> 百万元
    history = []
    for y in years:
        ir = inc[y]
        br = bs[y]
        cr = cf.get(y, {})

        revenue = _num(ir.get("revenue")) / scale or _num(ir.get("total_revenue")) / scale
        cogs = _num(ir.get("oper_cost")) / scale
        gross_profit = revenue - cogs

        # D&A from cashflow statement (fixed asset depr + intangible amort + lt deferred exp amort + rou depr)
        da = (
            _num(cr.get("depr_fa_coga_dpba"))
            + _num(cr.get("amort_intang_assets"))
            + _num(cr.get("lt_amort_deferred_exp"))
        ) / scale

        # Operating expenses (selling + admin + R&D + taxes & surcharges), strip D&A to avoid double counting
        raw_opex = (
            _num(ir.get("sell_exp"))
            + _num(ir.get("admin_exp"))
            + _num(ir.get("rd_exp"))
            + _num(ir.get("biz_tax_surchg"))
        ) / scale
        opex_ex_da = max(raw_opex - da, 0.0)
        ebit = gross_profit - opex_ex_da - da

        fin_exp = _num(ir.get("fin_exp")) / scale
        int_exp = _num(ir.get("int_exp")) / scale or max(fin_exp, 0.0)
        int_inc = _num(ir.get("int_inc")) / scale or max(-fin_exp, 0.0)
        pbt = _num(ir.get("total_profit")) / scale or (ebit + int_inc - int_exp)
        tax = _num(ir.get("income_tax")) / scale
        net_income = _num(ir.get("n_income")) / scale or (pbt - tax)
        net_income_parent = _num(ir.get("n_income_attr_p")) / scale or net_income

        # Balance sheet buckets
        cash = (_num(br.get("money_cap")) + _num(br.get("trad_asset"))) / scale
        ar = (_num(br.get("notes_receiv")) + _num(br.get("accounts_receiv")) + _num(br.get("receiv_financing"))) / scale
        inv = _num(br.get("inventories")) / scale
        ap = (_num(br.get("notes_payable")) + _num(br.get("acct_payable"))) / scale
        nwc = ar + inv - ap

        ppe = (
            _num(br.get("fix_assets"))
            + _num(br.get("cip"))
            + _num(br.get("intan_assets"))
            + _num(br.get("r_and_d"))
        ) / scale
        total_assets = _num(br.get("total_assets")) / scale
        other_assets = total_assets - cash - nwc - ppe

        debt = (
            _num(br.get("st_borr"))
            + _num(br.get("non_cur_liab_due_1y"))
            + _num(br.get("lt_borr"))
            + _num(br.get("bond_payable"))
            + _num(br.get("lease_liab"))
        ) / scale
        total_liab = _num(br.get("total_liab")) / scale
        equity_parent = _num(br.get("total_hldr_eqy_exc_min_int")) / scale
        minority_interest = _num(br.get("minority_int")) / scale
        equity_total = _num(br.get("total_hldr_eqy_inc_min_int")) / scale or (equity_parent + minority_interest)
        # Reconcile other_liabilities so Assets = Debt + Other Liabilities + Minority Interest + Equity(parent)
        other_liabilities = total_assets - debt - minority_interest - equity_parent

        cfo = _num(cr.get("n_cashflow_act")) / scale
        capex = _num(cr.get("c_pay_acq_const_fiolta")) / scale
        dividends = _num(cr.get("c_pay_dist_dpcp_int_exp")) / scale  # includes interest; refined below if needed
        # Prefer pure equity dividend if available, else estimate conservatively
        if int_exp > 0 and dividends > int_exp:
            dividends_est = max(dividends - int_exp, 0.0)
        else:
            dividends_est = max(dividends, 0.0)

        # Reconcile rounded balance sheet buckets so Assets == Debt + Minority + Other Liab + Equity exactly
        cash_r = round(cash, 2)
        nwc_r = round(nwc, 2)
        ppe_r = round(ppe, 2)
        other_assets_r = round(other_assets, 2)
        total_assets_r = round(cash_r + nwc_r + ppe_r + other_assets_r, 2)
        debt_r = round(debt, 2)
        mi_r = round(minority_interest, 2)
        equity_r = round(equity_parent, 2)
        other_liabilities_r = round(total_assets_r - debt_r - mi_r - equity_r, 2)

        history.append({
            "year": f"{y}A",
            "revenue": round(revenue, 2),
            "cogs": round(cogs, 2),
            "gross_profit": round(gross_profit, 2),
            "opex": round(opex_ex_da, 2),
            "da": round(da, 2),
            "ebit": round(ebit, 2),
            "ebitda": round(ebit + da, 2),
            "interest_income": round(int_inc, 2),
            "interest_expense": round(int_exp, 2),
            "pbt": round(pbt, 2),
            "tax": round(tax, 2),
            "net_income": round(net_income, 2),
            "net_income_parent": round(net_income_parent, 2),
            "cash": cash_r,
            "ar": round(ar, 2),
            "inventory": round(inv, 2),
            "ap": round(ap, 2),
            "nwc": nwc_r,
            "ppe": ppe_r,
            "other_assets": other_assets_r,
            "total_assets": total_assets_r,
            "debt": debt_r,
            "minority_interest": mi_r,
            "other_liabilities": other_liabilities_r,
            "equity": equity_r,
            "equity_total": round(equity_total, 2),
            "cfo": round(cfo, 2),
            "capex": round(capex, 2),
            "dividends": round(dividends_est, 2),
        })

    return {
        "company": company,
        "ts_code": ts_code,
        "industry": industry,
        "unit": "百万元",
        "currency": "CNY",
        "cutoff": end,
        "trade_date": trade_date,
        "source": "Tushare（income、balancesheet、cashflow、daily_basic、daily）",
        "fetched_at": dt.datetime.now().isoformat(timespec="seconds"),
        "market": {
            "price": round(price, 2),
            "shares": round(shares, 2),
            "market_cap": round(market_cap, 2),
            "benchmark": benchmark,
            "beta_raw": beta_raw,
            "beta_adj": beta_adj,
            "beta_obs": beta_n,
        },
        "history": history,
    }


def compute_historical_drivers(history: list[dict]) -> dict[str, list[float]]:
    """Derive annual historical driver ratios and working capital days from normalized statements."""
    out: dict[str, list[float]] = {
        "revenue_growth": [], "gross_margin": [], "opex_ratio": [], "da_ratio": [],
        "capex_ratio": [], "nwc_ratio": [], "dso": [], "dio": [], "dpo": [],
        "tax_rate": [], "payout": [], "interest_rate_on_cash": [], "interest_rate_on_debt": [],
    }
    for i, h in enumerate(history):
        rev = h["revenue"]
        cogs = h.get("cogs", rev - h.get("gross_profit", 0.0))
        if i > 0 and history[i - 1]["revenue"] > 0:
            out["revenue_growth"].append(rev / history[i - 1]["revenue"] - 1.0)
        if rev > 0:
            out["gross_margin"].append(h.get("gross_profit", rev - cogs) / rev)
            out["opex_ratio"].append(max(h.get("opex", 0.0), 0.0) / rev)
            out["da_ratio"].append(max(h.get("da", 0.0), 0.0) / rev)
            out["capex_ratio"].append(max(h.get("capex", 0.0), 0.0) / rev)
            out["nwc_ratio"].append(h.get("nwc", 0.0) / rev)
            if "ar" in h:
                out["dso"].append(max(h["ar"], 0.0) / rev * 365.0)
        if cogs > 0:
            if "inventory" in h:
                out["dio"].append(max(h["inventory"], 0.0) / cogs * 365.0)
            if "ap" in h:
                out["dpo"].append(max(h["ap"], 0.0) / cogs * 365.0)
        pbt = h.get("pbt", 0.0)
        tax = h.get("tax", 0.0)
        if pbt > 0 and tax >= 0:
            out["tax_rate"].append(_clamp(tax / pbt, 0.0, 0.35))
        ni = h.get("net_income_parent", h.get("net_income", 0.0))
        if ni > 0 and h.get("dividends", 0.0) >= 0:
            out["payout"].append(_clamp(h["dividends"] / ni, 0.0, 0.9))
        if i > 0:
            prev_cash = history[i - 1].get("cash", 0.0)
            prev_debt = history[i - 1].get("debt", 0.0)
            if prev_cash > 0 and h.get("interest_income", 0.0) >= 0:
                out["interest_rate_on_cash"].append(_clamp(h["interest_income"] / prev_cash, 0.0, 0.06))
            if prev_debt > 0 and h.get("interest_expense", 0.0) >= 0:
                out["interest_rate_on_debt"].append(_clamp(h["interest_expense"] / prev_debt, 0.01, 0.12))
    return out


def build_wacc(market: dict, base_bs: dict, hist_drivers: dict, rf: float = 0.022, erp: float = 0.055,
               tax_rate: float = 0.15) -> dict:
    """Build transparent CAPM WACC components from market cap, debt, beta, Rf, and ERP."""
    beta_raw = market.get("beta_raw", 1.0)
    beta = market.get("beta_adj", 1.0)
    ke = rf + beta * erp
    kd_pretax = _median(hist_drivers.get("interest_rate_on_debt", []), 0.04)
    kd_after = kd_pretax * (1.0 - tax_rate)
    mcap = max(_num(market.get("market_cap"), 0.0), 0.0)
    debt = max(_num(base_bs.get("debt"), 0.0), 0.0)
    total_cap = mcap + debt
    if total_cap > 0:
        we = mcap / total_cap
        wd = debt / total_cap
    else:
        we, wd = 1.0, 0.0
    wacc = we * ke + wd * kd_after
    return {
        "rf": round(rf, 4),
        "beta_raw": round(beta_raw, 3),
        "beta": round(beta, 3),
        "erp": round(erp, 4),
        "ke": round(ke, 4),
        "kd_pretax": round(kd_pretax, 4),
        "tax_rate": round(tax_rate, 4),
        "kd_aftertax": round(kd_after, 4),
        "equity_value_mkt": round(mcap, 2),
        "debt_value": round(debt, 2),
        "equity_weight": round(we, 4),
        "debt_weight": round(wd, 4),
        "wacc": round(wacc, 4),
    }


def seed_model_inputs(raw: dict, forecast_years: int = 5, consensus: dict | None = None,
                      overrides: dict | None = None, rf: float = 0.022, erp: float = 0.055,
                      g: float = 0.03, use_wc_days: bool = True, mid_year: bool = True,
                      exit_ebitda_multiple: float | None = None) -> dict:
    """Convert normalized historical financials into an assumption-tracked model-inputs.json."""
    history = raw["history"]
    if not history:
        raise ValueError("history must contain at least one annual period")
    last = history[-1]
    base_yr_num = int(str(last["year"]).rstrip("AE"))
    years = [f"{base_yr_num + i}E" for i in range(1, forecast_years + 1)]
    hd = compute_historical_drivers(history)

    # Historical medians (last 3 years)
    recent = lambda key, default: _median(hd.get(key, [])[-3:], default)
    hist_g = _clamp(recent("revenue_growth", 0.10), -0.15, 0.40)
    hist_gm = _clamp(recent("gross_margin", 0.30), 0.05, 0.90)
    hist_opex = _clamp(recent("opex_ratio", 0.15), 0.01, 0.60)
    hist_da = _clamp(recent("da_ratio", 0.04), 0.005, 0.25)
    hist_capex = _clamp(recent("capex_ratio", 0.05), 0.005, 0.35)
    hist_nwc = _clamp(recent("nwc_ratio", 0.10), -0.30, 0.60)
    hist_dso = _clamp(recent("dso", 45.0), 0.0, 250.0)
    hist_dio = _clamp(recent("dio", 55.0), 0.0, 300.0)
    hist_dpo = _clamp(recent("dpo", 50.0), 0.0, 250.0)
    hist_tax = _clamp(recent("tax_rate", 0.15), 0.05, 0.28)
    hist_payout = _clamp(recent("payout", 0.20), 0.0, 0.80)
    r_cash = round(recent("interest_rate_on_cash", 0.015), 4)
    r_debt = round(recent("interest_rate_on_debt", 0.038), 4) if last.get("debt", 0.0) > 0 else 0.0

    # Revenue growth & consensus-implied operating leverage (opex_ratio):
    # Blend sell-side consensus for revenue AND net margin when available, then smoothly fade growth to g + 2pp.
    cons_by_yr = (consensus or {}).get("consensus", {}).get("by_year", {}) if consensus else {}
    rev_growth_base: list[float] = []
    rev_sources: list[str] = []
    opex_base: list[float] = []
    opex_sources: list[str] = []
    prev_rev = last["revenue"]
    terminal_anchor = g + 0.02
    for idx, y_label in enumerate(years):
        y_key = y_label.rstrip("E")
        c_row = cons_by_yr.get(y_key, {})
        c_rev_yi = (c_row.get("revenue") or {}).get("median")
        c_np_yi = (c_row.get("net_profit") or {}).get("median")
        if c_rev_yi is not None and prev_rev > 0:
            # consensus.json is in 亿元 -> 百万元 = * 100
            c_rev_mn = float(c_rev_yi) * 100.0
            gr = _clamp(c_rev_mn / prev_rev - 1.0, -0.30, 1.50)
            rev_growth_base.append(round(gr, 4))
            rev_sources.append("consensus")
            prev_rev = c_rev_mn
            if c_np_yi is not None and c_rev_yi > 0:
                cons_nm = float(c_np_yi) / float(c_rev_yi)
                implied_ebit_m = cons_nm / (1.0 - hist_tax) if cons_nm > 0 else cons_nm
                implied_opex = _clamp(hist_gm - hist_da - implied_ebit_m, 0.03, 0.65)
                opex_base.append(round(implied_opex, 4))
                opex_sources.append("consensus")
            else:
                opex_base.append(round(opex_base[-1] if opex_base else hist_opex, 4))
                opex_sources.append("ai_estimate")
        else:
            start_g = rev_growth_base[-1] if rev_growth_base else hist_g
            rem = forecast_years - idx
            step_frac = 1.0 / max(rem, 1)
            gr = start_g + (terminal_anchor - start_g) * step_frac
            rev_growth_base.append(round(gr, 4))
            rev_sources.append("ai_estimate")
            prev_rev = prev_rev * (1.0 + gr)
            opex_base.append(round(opex_base[-1] if opex_base else hist_opex, 4))
            opex_sources.append("ai_estimate")

    # CapEx converges smoothly toward D&A * 1.15 in terminal year for steady-state reinvestment consistency
    capex_base = [
        round(hist_capex + (max(hist_da * 1.15, hist_capex * 0.7) - hist_capex) * (i / max(forecast_years - 1, 1)), 4)
        for i in range(forecast_years)
    ]

    def _make_scen(g_shift: float, gm_shift: float, opex_shift: float) -> dict[str, list[float]]:
        sc = {
            "revenue_growth": [round(x + g_shift, 4) for x in rev_growth_base],
            "gross_margin": [round(_clamp(hist_gm + gm_shift, 0.03, 0.92), 4)] * forecast_years,
            "opex_ratio": [round(_clamp(x + opex_shift, 0.02, 0.65), 4) for x in opex_base],
            "da_ratio": [round(hist_da, 4)] * forecast_years,
            "capex_ratio": list(capex_base),
            "tax_rate": [round(hist_tax, 4)] * forecast_years,
        }
        if use_wc_days and hd.get("dso") and hd.get("dio") and hd.get("dpo"):
            sc["dso"] = [round(hist_dso, 1)] * forecast_years
            sc["dio"] = [round(hist_dio, 1)] * forecast_years
            sc["dpo"] = [round(hist_dpo, 1)] * forecast_years
        else:
            sc["nwc_ratio"] = [round(hist_nwc, 4)] * forecast_years
        return sc

    scenarios = {
        "中性": _make_scen(0.0, 0.0, 0.0),
        "乐观": _make_scen(0.03, 0.015, -0.005),
        "悲观": _make_scen(-0.03, -0.015, 0.005),
    }

    wacc_build = build_wacc(raw.get("market", {}), last, hd, rf=rf, erp=erp, tax_rate=hist_tax)
    w0 = wacc_build["wacc"]
    wacc_grid = [round(max(w0 - 0.01, g + 0.015), 4), round(max(w0 - 0.005, g + 0.01), 4), round(w0, 4),
                 round(w0 + 0.005, 4), round(w0 + 0.01, 4)]
    g_grid = [round(max(g - 0.01, 0.005), 4), round(max(g - 0.005, 0.01), 4), round(g, 4),
              round(min(g + 0.005, w0 - 0.01), 4), round(min(g + 0.01, w0 - 0.005), 4)]

    assumptions_meta = {
        "history": {"source": "fact", "detail": raw.get("source", "财报历史数据")},
        "revenue_growth": {"source": "consensus+ai_estimate" if "consensus" in rev_sources else "ai_estimate",
                           "per_year": rev_sources,
                           "detail": "前序年度优先采用卖方一致预期中位数，后续线性收敛至永续增长+2pp"},
        "gross_margin": {"source": "ai_estimate", "detail": f"近3年历史中位数 {hist_gm:.1%}，待结合行业格局复核"},
        "opex_ratio": {"source": "consensus+ai_estimate" if "consensus" in opex_sources else "ai_estimate",
                       "per_year": opex_sources,
                       "detail": "有卖方一致预期净利时按盈利预测反推经营杠杆费用率，后续年度保持稳态" if "consensus" in opex_sources else f"近3年历史中位数 {hist_opex:.1%}（已剔除折旧摊销）"},
        "da_ratio": {"source": "ai_estimate", "detail": f"近3年历史中位数 {hist_da:.1%}"},
        "capex_ratio": {"source": "ai_estimate", "detail": "由历史资本开支强度线性向末年稳态再投资收敛"},
        "working_capital": {"source": "ai_estimate",
                            "detail": "DSO/DIO/DPO 近3年历史中位数" if "dso" in scenarios["中性"] else "NWC/收入历史中位数"},
        "wacc": {"source": "fact+ai_estimate",
                 "detail": f"CAPM: Rf={rf:.2%}, Blume Beta={wacc_build['beta']:.2f} (Raw {wacc_build['beta_raw']:.2f}), ERP={erp:.2%}"},
    }

    dcf_block: dict[str, Any] = {
        "wacc": w0,
        "g": g,
        "shares": raw.get("market", {}).get("shares", 100.0),
        "price": raw.get("market", {}).get("price"),
        "mid_year": mid_year,
        "first_period": 0.5 if mid_year else 1.0,
        "wacc_build": wacc_build,
        "wacc_grid": sorted(set(wacc_grid)),
        "g_grid": sorted(set(g_grid)),
    }
    if exit_ebitda_multiple is not None:
        dcf_block["exit_ebitda_multiple"] = exit_ebitda_multiple

    model_inputs: dict[str, Any] = {
        "company": raw["company"],
        "ts_code": raw.get("ts_code", ""),
        "unit": raw.get("unit", "百万元"),
        "currency": raw.get("currency", "CNY"),
        "cutoff": raw.get("cutoff", ""),
        "base_year": last["year"],
        "years": years,
        "history": history,
        "base": {
            "revenue": last["revenue"],
            "cash": last["cash"],
            "nwc": last["nwc"],
            "ppe": last["ppe"],
            "other_assets": last["other_assets"],
            "debt": last["debt"],
            "minority_interest": last.get("minority_interest", 0.0),
            "other_liabilities": last["other_liabilities"],
            "equity": last["equity"],
        },
        "scenarios": scenarios,
        "interest_rate_on_cash": r_cash,
        "interest_rate_on_debt": r_debt,
        "payout": round(hist_payout, 3),
        "dcf": dcf_block,
        "assumptions_meta": assumptions_meta,
    }

    if overrides:
        for k, v in overrides.items():
            if k == "scenarios" and isinstance(v, dict):
                for sname, svals in v.items():
                    model_inputs["scenarios"].setdefault(sname, {}).update(svals)
                    for dk in svals:
                        model_inputs["assumptions_meta"][dk] = {"source": "user_override", "detail": f"用户覆盖（{sname}）"}
            elif k == "dcf" and isinstance(v, dict):
                model_inputs["dcf"].update(v)
                model_inputs["assumptions_meta"]["dcf_override"] = {"source": "user_override", "detail": f"用户覆盖 DCF 参数: {sorted(v)}"}
            else:
                model_inputs[k] = v
                model_inputs["assumptions_meta"][k] = {"source": "user_override", "detail": "用户覆盖"}

    return model_inputs


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("ts_code", nargs="?", help="A-share Tushare code, e.g. 688521.SH")
    ap.add_argument("--end", help="Cutoff date YYYYMMDD (required unless --from-json)")
    ap.add_argument("--from-json", type=Path, help="Offline normalized raw financials JSON")
    ap.add_argument("--raw-out", type=Path, help="Optional path to save normalized historical financials JSON")
    ap.add_argument("--out", type=Path, required=True, help="Output model-inputs.json path")
    ap.add_argument("--years", type=int, default=5, help="Historical annual periods to fetch (default 5)")
    ap.add_argument("--forecast-years", type=int, default=5, help="Explicit forecast years (default 5)")
    ap.add_argument("--consensus", type=Path, help="Optional consensus.json from fetch_peer_multiples.py")
    ap.add_argument("--overrides", type=Path, help="Optional user overrides JSON")
    ap.add_argument("--benchmark", default="000300.SH")
    ap.add_argument("--rf", type=float, default=0.022, help="Risk-free rate (default 2.2% China 10Y CGB)")
    ap.add_argument("--erp", type=float, default=0.055, help="Equity risk premium (default 5.5%)")
    ap.add_argument("--g", type=float, default=0.03, help="Terminal perpetual growth rate (default 3.0%)")
    ap.add_argument("--exit-multiple", type=float, help="Optional terminal EV/EBITDA exit multiple cross-check")
    ap.add_argument("--no-wc-days", action="store_true", help="Use nwc_ratio instead of DSO/DIO/DPO")
    ap.add_argument("--year-end", action="store_true", help="Use year-end discounting instead of mid-year convention")
    a = ap.parse_args(argv)

    if a.from_json:
        raw = json.loads(a.from_json.read_text(encoding="utf-8-sig"))
    else:
        if not a.ts_code or not a.end:
            raise SystemExit("请提供 ts_code 与 --end，或使用 --from-json")
        raw = fetch_from_tushare(a.ts_code, a.end, max_years=a.years, benchmark=a.benchmark)

    if a.raw_out:
        a.raw_out.parent.mkdir(parents=True, exist_ok=True)
        a.raw_out.write_text(json.dumps(raw, ensure_ascii=False, indent=2), encoding="utf-8")

    cons = json.loads(a.consensus.read_text(encoding="utf-8-sig")) if a.consensus else None
    ov = json.loads(a.overrides.read_text(encoding="utf-8-sig")) if a.overrides else None
    model_inputs = seed_model_inputs(
        raw, forecast_years=a.forecast_years, consensus=cons, overrides=ov,
        rf=a.rf, erp=a.erp, g=a.g, use_wc_days=not a.no_wc_days,
        mid_year=not a.year_end, exit_ebitda_multiple=a.exit_multiple,
    )
    a.out.parent.mkdir(parents=True, exist_ok=True)
    a.out.write_text(json.dumps(model_inputs, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "company": model_inputs["company"],
        "history_years": [h["year"] for h in model_inputs["history"]],
        "forecast_years": model_inputs["years"],
        "wacc": model_inputs["dcf"]["wacc"],
        "shares": model_inputs["dcf"]["shares"],
        "wc_mode": "days" if "dso" in model_inputs["scenarios"]["中性"] else "ratio",
    }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
