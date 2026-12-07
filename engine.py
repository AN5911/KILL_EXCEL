"""
engine.py
---------
Complete institutional financial modeling, 3-statement integration,
DCF (FCFF & FCFE), Peer Comps, 5x5 Sensitivity, 8-Point Health Audit,
and Reverse DCF engine. All calculations are NaN/Zero-Division safe.
"""

from __future__ import annotations

import math
from typing import Any, Dict, List, Optional, Tuple

import numpy as np


def _s(val: Any, default: float = 0.0) -> float:
    """Safe finite float."""
    if val is None:
        return default
    try:
        f = float(val)
        return default if (math.isnan(f) or math.isinf(f)) else f
    except (TypeError, ValueError):
        return default


def safe_div(num: float, den: float, default: float = 0.0) -> float:
    """Division wrapped against zero/NaN."""
    num_f = _s(num, 0.0)
    den_f = _s(den, 0.0)
    if abs(den_f) < 1e-9:
        return default
    res = num_f / den_f
    return default if (math.isnan(res) or math.isinf(res)) else res


def calc_cagr(start_val: float, end_val: float, periods: int) -> float:
    """Safe CAGR calculation; returns 0.0 if either endpoint is non-positive."""
    if periods <= 0 or start_val <= 0 or end_val <= 0:
        return 0.0
    try:
        return (end_val / start_val) ** (1.0 / periods) - 1.0
    except Exception:
        return 0.0


def clamp(val: float, lo: float, hi: float) -> float:
    return max(lo, min(hi, val))


def _derive_assumptions(raw: Dict[str, Any]) -> Dict[str, Dict[str, float]]:
    """
    Calibrate Base, Bull, and Bear assumptions from historical financials,
    peer multiples, and currency/market region.
    """
    hist = raw["historical"]
    mkt = raw["market"]
    meta = raw["meta"]
    peers = raw["peers"]

    rev = hist["revenue"]
    ebitda = hist["ebitda"]
    da = hist["da"]
    ebt = hist["ebt"]
    tax = hist["tax"]
    interest = hist["interest"]
    rec = hist["receivables"]
    inv = hist["inventory"]
    pay = hist["payables"]
    cogs = hist["cogs"]
    ppe = hist["net_ppe"]
    capex = hist["capex"]
    ni = hist["net_income"]
    divs = hist["dividends"]
    debt = hist["total_debt"]

    # Historical 3Y / 4Y revenue CAGR
    cagr_3y = calc_cagr(rev[-4], rev[-1], 3) if len(rev) >= 4 else 0.0
    cagr_4y = calc_cagr(rev[0], rev[-1], max(1, len(rev) - 1))
    hist_growth = cagr_3y if cagr_3y != 0 else cagr_4y
    if hist_growth == 0:
        hist_growth = 0.08
    base_growth = round(clamp(hist_growth, 0.04, 0.22), 4)

    # Recent 2-3 year average EBITDA margin
    margins = [safe_div(e, r, 0.15) for e, r in zip(ebitda[-3:], rev[-3:]) if r > 0]
    avg_ebitda_margin = sum(margins) / len(margins) if margins else 0.18
    base_ebitda_margin = round(clamp(avg_ebitda_margin, -0.10, 0.65), 4)

    # COGS % of Revenue (used for WC days & Gross Margin)
    cogs_pcts = [safe_div(c, r, 0.55) for c, r in zip(cogs[-3:], rev[-3:]) if r > 0]
    base_cogs_pct = round(clamp(sum(cogs_pcts) / len(cogs_pcts) if cogs_pcts else 0.55, 0.15, 0.88), 4)

    # Tax rate
    eff_taxes = [safe_div(t, e, 0.25) for t, e in zip(tax[-3:], ebt[-3:]) if e > 0 and t >= 0]
    base_tax_rate = round(clamp(sum(eff_taxes) / len(eff_taxes) if eff_taxes else 0.25, 0.15, 0.32), 4)

    # CapEx % of Revenue
    capex_pcts = [safe_div(cx, r, 0.05) for cx, r in zip(capex[-3:], rev[-3:]) if r > 0]
    base_capex_pct = round(clamp(sum(capex_pcts) / len(capex_pcts) if capex_pcts else 0.05, 0.015, 0.18), 4)

    # Depreciation % of Beginning Net PP&E
    dep_pcts = [safe_div(d, p, 0.10) for d, p in zip(da[-3:], ppe[-3:]) if p > 0]
    base_dep_pct = round(clamp(sum(dep_pcts) / len(dep_pcts) if dep_pcts else 0.10, 0.04, 0.25), 4)

    # Working Capital Days
    latest_rev = max(rev[-1], 1.0)
    latest_cogs = max(cogs[-1], latest_rev * base_cogs_pct, 1.0)
    debtor_days = round(clamp(safe_div(rec[-1], latest_rev) * 365.0, 5.0, 180.0), 1)
    inv_days = round(clamp(safe_div(inv[-1], latest_cogs) * 365.0, 0.0, 180.0), 1)
    cred_days = round(clamp(safe_div(pay[-1], latest_cogs) * 365.0, 5.0, 180.0), 1)

    # Dividend Payout
    payouts = [safe_div(d, n, 0.20) for d, n in zip(divs[-3:], ni[-3:]) if n > 0]
    base_payout = round(clamp(sum(payouts) / len(payouts) if payouts else 0.20, 0.0, 0.65), 4)

    # Pre-tax cost of debt
    avg_debt = (debt[-1] + debt[-2]) / 2.0 if len(debt) >= 2 else debt[-1]
    if avg_debt > 1.0 and interest[-1] > 0:
        kd_pre = clamp(safe_div(interest[-1], avg_debt, mkt["rf_rate"] + 0.02), 0.03, 0.15)
    else:
        kd_pre = mkt["rf_rate"] + 0.018
    kd_pre = round(kd_pre, 4)

    # Terminal growth & Exit Multiple
    is_inr = meta["currency"] == "INR"
    base_term_g = 0.045 if is_inr else 0.025

    valid_ev_eb = [p["ev_ebitda"] for p in peers if 3.0 <= _s(p.get("ev_ebitda")) <= 45.0]
    if valid_ev_eb:
        med_ev_eb = float(np.median(valid_ev_eb))
        base_exit_mult = round(clamp(med_ev_eb, 8.0, 28.0), 2)
    else:
        base_exit_mult = 14.0 if is_inr else 13.0

    # Debt Repayment % per year (gentle deleveraging 4% or 0 if zero debt)
    debt_repay_pct = 0.04 if debt[-1] > 0 else 0.0

    base = {
        "sales_growth": base_growth,
        "ebitda_margin": base_ebitda_margin,
        "cogs_pct": base_cogs_pct,
        "tax_rate": base_tax_rate,
        "capex_pct": base_capex_pct,
        "dep_pct": base_dep_pct,
        "debtor_days": debtor_days,
        "inv_days": inv_days,
        "cred_days": cred_days,
        "dividend_payout": base_payout,
        "kd_pre": kd_pre,
        "term_growth": base_term_g,
        "exit_multiple": base_exit_mult,
        "debt_repay_pct": debt_repay_pct,
    }

    bull = dict(base)
    bull["sales_growth"] = round(clamp(base_growth + 0.035, 0.05, 0.30), 4)
    bull["ebitda_margin"] = round(clamp(base_ebitda_margin + 0.020, -0.05, 0.70), 4)
    bull["capex_pct"] = round(max(0.01, base_capex_pct - 0.005), 4)
    bull["term_growth"] = round(base_term_g + 0.005, 4)
    bull["exit_multiple"] = round(base_exit_mult + 2.0, 2)

    bear = dict(base)
    bear["sales_growth"] = round(clamp(base_growth - 0.035, 0.01, 0.18), 4)
    bear["ebitda_margin"] = round(clamp(base_ebitda_margin - 0.025, -0.15, 0.60), 4)
    bear["capex_pct"] = round(min(0.22, base_capex_pct + 0.005), 4)
    bear["term_growth"] = round(max(0.015, base_term_g - 0.005), 4)
    bear["exit_multiple"] = round(max(5.0, base_exit_mult - 2.0), 2)

    return {"Base": base, "Bull": bull, "Bear": bear}


def _compute_wacc(mkt: Dict[str, Any], hist: Dict[str, Any], assump: Dict[str, float]) -> Dict[str, float]:
    """Compute CAPM Cost of Equity, After-Tax Cost of Debt, and WACC."""
    rf = _s(mkt["rf_rate"], 0.069)
    beta = _s(mkt["beta"], 1.0)
    erp = _s(mkt["erp"], 0.062)
    ke = rf + beta * erp

    kd_pre = _s(assump["kd_pre"], rf + 0.02)
    tax_r = _s(assump["tax_rate"], 0.25)
    kd_after = kd_pre * (1.0 - tax_r)

    mcap = max(_s(mkt["market_cap"], 1.0), 0.0)
    total_debt = max(_s(hist["total_debt"][-1], 0.0), 0.0)
    total_cap = mcap + total_debt
    we = safe_div(mcap, total_cap, 1.0)
    wd = safe_div(total_debt, total_cap, 0.0)

    wacc = we * ke + wd * kd_after
    # Ensure WACC safely exceeds terminal growth
    min_wacc = assump["term_growth"] + 0.02
    if wacc < min_wacc:
        wacc = min_wacc

    return {
        "rf": round(rf, 4),
        "beta": round(beta, 2),
        "erp": round(erp, 4),
        "ke": round(ke, 4),
        "kd_pre": round(kd_pre, 4),
        "tax_rate": round(tax_r, 4),
        "kd_after": round(kd_after, 4),
        "market_cap": round(mcap, 2),
        "total_debt": round(total_debt, 2),
        "weight_equity": round(we, 4),
        "weight_debt": round(wd, 4),
        "wacc": round(wacc, 4),
    }


def _compute_historical_ratios(hist: Dict[str, Any]) -> Dict[str, Any]:
    """Compute 20+ financial ratios plus 3-Step & 5-Step DuPont ROE for all 5 historical years."""
    n = len(hist["years"])
    ratios: Dict[str, List[float]] = {
        # Profitability
        "gross_margin": [],
        "ebitda_margin": [],
        "ebit_margin": [],
        "net_margin": [],
        "roe": [],
        "roa": [],
        "roic": [],
        # Liquidity
        "current_ratio": [],
        "quick_ratio": [],
        "cash_ratio": [],
        # Solvency
        "debt_to_equity": [],
        "debt_to_assets": [],
        "net_debt_to_ebitda": [],
        "interest_coverage": [],
        # Efficiency
        "asset_turnover": [],
        "fixed_asset_turnover": [],
        "debtor_days": [],
        "inventory_days": [],
        "creditor_days": [],
        "ccc_days": [],
        # Cash Quality
        "cfo_to_ebitda": [],
        "fcf_margin": [],
        # 3-Step & 5-Step DuPont Components
        "dupont_net_margin": [],
        "dupont_asset_turnover": [],
        "dupont_equity_multiplier": [],
        "dupont_roe_3step": [],
        "dupont_tax_burden": [],
        "dupont_interest_burden": [],
        "dupont_ebit_margin": [],
        "dupont_roe_5step": [],
    }

    for i in range(n):
        rev = hist["revenue"][i]
        cogs = hist["cogs"][i]
        gp = hist["gross_profit"][i]
        ebitda = hist["ebitda"][i]
        ebit = hist["ebit"][i]
        interest = hist["interest"][i]
        ebt = hist["ebt"][i]
        tax = hist["tax"][i]
        ni = hist["net_income"][i]

        cash = hist["cash"][i]
        rec = hist["receivables"][i]
        inv = hist["inventory"][i]
        ca = hist["current_assets"][i]
        ppe = hist["net_ppe"][i]
        ta = hist["total_assets"][i]
        pay = hist["payables"][i]
        cl = hist["current_liabilities"][i]
        debt = hist["total_debt"][i]
        eq = hist["total_equity"][i]

        cfo = hist["cfo"][i]
        fcf = hist["fcf"][i]

        eff_tax = clamp(safe_div(tax, ebt, 0.25), 0.0, 0.5) if ebt > 0 else 0.25
        nopat = ebit * (1.0 - eff_tax) if ebit > 0 else ebit
        invested_cap = max(debt + eq - cash, 1.0)

        gm = safe_div(gp, rev)
        ebitda_m = safe_div(ebitda, rev)
        ebit_m = safe_div(ebit, rev)
        nm = safe_div(ni, rev)
        roe = safe_div(ni, eq) if eq > 0 else 0.0
        roa = safe_div(ni, ta)
        roic = safe_div(nopat, invested_cap)

        curr_r = safe_div(ca, cl)
        quick_r = safe_div(ca - inv, cl)
        cash_r = safe_div(cash, cl)

        d_to_e = safe_div(debt, eq) if eq > 0 else 0.0
        d_to_a = safe_div(debt, ta)
        net_debt = debt - cash
        nd_ebitda = safe_div(net_debt, ebitda) if ebitda > 0 else 0.0
        int_cov = safe_div(ebit, interest) if interest > 0 else (50.0 if ebit > 0 else 0.0)

        at = safe_div(rev, ta)
        fat = safe_div(rev, ppe)
        d_days = safe_div(rec, rev) * 365.0
        i_days = safe_div(inv, cogs) * 365.0 if cogs > 0 else 0.0
        c_days = safe_div(pay, cogs) * 365.0 if cogs > 0 else 0.0
        ccc = d_days + i_days - c_days

        cfo_eb = safe_div(cfo, ebitda) if ebitda > 0 else 0.0
        fcf_m = safe_div(fcf, rev)

        # DuPont
        eq_mult = safe_div(ta, eq) if eq > 0 else 0.0
        roe_3 = nm * at * eq_mult
        tax_b = safe_div(ni, ebt) if ebt != 0 else 0.0
        int_b = safe_div(ebt, ebit) if ebit != 0 else 0.0
        roe_5 = tax_b * int_b * ebit_m * at * eq_mult

        vals = {
            "gross_margin": gm, "ebitda_margin": ebitda_m, "ebit_margin": ebit_m,
            "net_margin": nm, "roe": roe, "roa": roa, "roic": roic,
            "current_ratio": curr_r, "quick_ratio": quick_r, "cash_ratio": cash_r,
            "debt_to_equity": d_to_e, "debt_to_assets": d_to_a,
            "net_debt_to_ebitda": nd_ebitda, "interest_coverage": int_cov,
            "asset_turnover": at, "fixed_asset_turnover": fat,
            "debtor_days": d_days, "inventory_days": i_days,
            "creditor_days": c_days, "ccc_days": ccc,
            "cfo_to_ebitda": cfo_eb, "fcf_margin": fcf_m,
            "dupont_net_margin": nm, "dupont_asset_turnover": at,
            "dupont_equity_multiplier": eq_mult, "dupont_roe_3step": roe_3,
            "dupont_tax_burden": tax_b, "dupont_interest_burden": int_b,
            "dupont_ebit_margin": ebit_m, "dupont_roe_5step": roe_5,
        }
        for k, v in vals.items():
            ratios[k].append(round(_s(v), 4))

    # Plain-English DuPont driver diagnosis on latest year
    latest_nm = ratios["dupont_net_margin"][-1]
    latest_at = ratios["dupont_asset_turnover"][-1]
    latest_em = ratios["dupont_equity_multiplier"][-1]
    latest_roe = ratios["dupont_roe_3step"][-1]

    if latest_roe <= 0:
        dupont_verdict = "ROE is currently negative/zero due to compressed or negative net margins."
    elif latest_em > 3.0 and latest_nm < 0.08:
        dupont_verdict = "Leverage-Driven ROE: High Equity Multiplier (>3.0x) is boosting ROE despite thin profit margins."
    elif latest_nm >= 0.15:
        dupont_verdict = "Margin-Driven Quality ROE: Strong Net Profit Margins are the primary engine of shareholder returns."
    elif latest_at >= 1.2:
        dupont_verdict = "Efficiency-Driven ROE: High Asset Turnover is generating strong returns on capital."
    else:
        dupont_verdict = "Balanced ROE: Returns are evenly supported by profitability, asset efficiency, and modest leverage."

    ratios["dupont_verdict"] = dupont_verdict
    return ratios


def _project_3_statements_and_dcf(
    hist: Dict[str, Any],
    mkt: Dict[str, Any],
    assump: Dict[str, float],
    wacc_data: Dict[str, float],
    forecast_years: int,
) -> Dict[str, Any]:
    """
    Run integrated Supporting Schedules + 3-Statement Forecast (5 or 10 years)
    with exact Balance Sheet Check = 0.00, plus FCFF & FCFE DCF valuation.
    """
    years_lbl = [f"FY+{t}" for t in range(1, forecast_years + 1)]

    # Base (Year 0 = latest historical)
    prev_rev = hist["revenue"][-1]
    prev_cash = hist["cash"][-1]
    prev_ar = hist["receivables"][-1]
    prev_inv = hist["inventory"][-1]
    other_ca = hist["other_ca"][-1]
    prev_ppe = hist["net_ppe"][-1]
    other_nca = hist["other_nca"][-1]
    prev_ap = hist["payables"][-1]
    other_cl = hist["other_cl"][-1]
    prev_debt = hist["total_debt"][-1]
    st_share = safe_div(hist["st_debt"][-1], prev_debt, 0.35) if prev_debt > 0 else 0.35
    other_ncl = hist["other_ncl"][-1]
    prev_eq = hist["total_equity"][-1]

    prev_nwc = prev_ar + prev_inv + other_ca - prev_ap - other_cl

    proj: Dict[str, List[float]] = {
        k: []
        for k in [
            "revenue", "cogs", "gross_profit", "sga_other", "ebitda", "da", "ebit",
            "interest", "ebt", "tax", "net_income", "dividends", "retained_earnings",
            "beg_ppe", "capex", "end_ppe",
            "beg_debt", "net_borrowing", "end_debt",
            "receivables", "inventory", "payables", "nwc", "change_nwc",
            "cash", "other_ca", "current_assets", "other_nca", "total_assets",
            "st_debt", "other_cl", "current_liabilities", "lt_debt", "other_ncl",
            "total_liabilities", "total_equity", "bs_check",
            "cfo", "cfi", "cff", "net_cash_flow",
            "nopat", "fcff", "discount_factor", "pv_fcff",
            "fcfe", "discount_factor_ke", "pv_fcfe",
        ]
    }

    wacc = wacc_data["wacc"]
    ke = wacc_data["ke"]

    for t in range(1, forecast_years + 1):
        # Gentle fade if 10Y forecast so growth doesn't stay extreme for a full decade
        g_t = assump["sales_growth"]
        if forecast_years == 10 and t > 5:
            fade = (t - 5) / 5.0
            g_t = assump["sales_growth"] * (1.0 - fade) + assump["term_growth"] * fade

        rev = prev_rev * (1.0 + g_t)
        cogs = rev * assump["cogs_pct"]
        gp = rev - cogs
        ebitda = rev * assump["ebitda_margin"]
        sga = gp - ebitda

        # PP&E schedule
        beg_ppe = prev_ppe
        capex = rev * assump["capex_pct"]
        da = beg_ppe * assump["dep_pct"]
        end_ppe = max(0.0, beg_ppe + capex - da)

        ebit = ebitda - da

        # Debt schedule
        beg_debt = prev_debt
        net_borrowing = -beg_debt * assump["debt_repay_pct"]
        end_debt = max(0.0, beg_debt + net_borrowing)
        avg_debt = (beg_debt + end_debt) / 2.0
        interest = avg_debt * assump["kd_pre"]

        ebt = ebit - interest
        tax = max(0.0, ebt * assump["tax_rate"])
        ni = ebt - tax
        dividends = max(0.0, ni * assump["dividend_payout"])
        ret_earn = ni - dividends

        # Working Capital schedule
        ar = rev * assump["debtor_days"] / 365.0
        inv = cogs * assump["inv_days"] / 365.0
        ap = cogs * assump["cred_days"] / 365.0
        nwc = ar + inv + other_ca - ap - other_cl
        change_nwc = nwc - prev_nwc

        # Cash Flow statement
        cfo = ni + da - change_nwc
        cfi = -capex
        cff = net_borrowing - dividends
        net_cf = cfo + cfi + cff
        cash = prev_cash + net_cf

        # Balance Sheet
        curr_assets = cash + ar + inv + other_ca
        total_assets = curr_assets + end_ppe + other_nca

        st_debt = end_debt * st_share
        lt_debt = end_debt - st_debt
        curr_liab = ap + st_debt + other_cl
        total_liab = curr_liab + lt_debt + other_ncl
        total_eq = prev_eq + ret_earn
        bs_check = total_assets - (total_liab + total_eq)

        # DCF (FCFF & FCFE)
        tax_ebit = max(0.0, ebit * assump["tax_rate"])
        nopat = ebit - tax_ebit
        fcff = nopat + da - capex - change_nwc
        df = 1.0 / ((1.0 + wacc) ** t)
        pv_fcff = fcff * df

        fcfe = ni + da - capex - change_nwc + net_borrowing
        df_ke = 1.0 / ((1.0 + ke) ** t)
        pv_fcfe = fcfe * df_ke

        step = {
            "revenue": rev, "cogs": cogs, "gross_profit": gp, "sga_other": sga,
            "ebitda": ebitda, "da": da, "ebit": ebit, "interest": interest,
            "ebt": ebt, "tax": tax, "net_income": ni, "dividends": dividends,
            "retained_earnings": ret_earn,
            "beg_ppe": beg_ppe, "capex": capex, "end_ppe": end_ppe,
            "beg_debt": beg_debt, "net_borrowing": net_borrowing, "end_debt": end_debt,
            "receivables": ar, "inventory": inv, "payables": ap, "nwc": nwc, "change_nwc": change_nwc,
            "cash": cash, "other_ca": other_ca, "current_assets": curr_assets,
            "other_nca": other_nca, "total_assets": total_assets,
            "st_debt": st_debt, "other_cl": other_cl, "current_liabilities": curr_liab,
            "lt_debt": lt_debt, "other_ncl": other_ncl, "total_liabilities": total_liab,
            "total_equity": total_eq, "bs_check": bs_check,
            "cfo": cfo, "cfi": cfi, "cff": cff, "net_cash_flow": net_cf,
            "nopat": nopat, "fcff": fcff, "discount_factor": df, "pv_fcff": pv_fcff,
            "fcfe": fcfe, "discount_factor_ke": df_ke, "pv_fcfe": pv_fcfe,
        }
        for k, v in step.items():
            proj[k].append(round(_s(v), 4))

        prev_rev = rev
        prev_cash = cash
        prev_ar = ar
        prev_inv = inv
        prev_ppe = end_ppe
        prev_debt = end_debt
        prev_nwc = nwc
        prev_eq = total_eq

    # Terminal Value & EV Bridge
    sum_pv_fcff = sum(proj["pv_fcff"])
    last_fcff = proj["fcff"][-1]
    last_ebitda = proj["ebitda"][-1]
    df_last = proj["discount_factor"][-1]

    g_term = assump["term_growth"]
    spread = max(0.01, wacc - g_term)
    tv_gordon = last_fcff * (1.0 + g_term) / spread
    pv_tv_gordon = tv_gordon * df_last
    ev_gordon = sum_pv_fcff + pv_tv_gordon

    tv_exit = max(0.0, last_ebitda * assump["exit_multiple"])
    pv_tv_exit = tv_exit * df_last
    ev_exit = sum_pv_fcff + pv_tv_exit

    latest_debt = hist["total_debt"][-1]
    latest_cash = hist["cash"][-1]
    latest_mi = hist["minority_interest"][-1]
    shares = max(mkt["shares"], 1e-4)

    eq_gordon = ev_gordon - latest_debt + latest_cash - latest_mi
    eq_exit = ev_exit - latest_debt + latest_cash - latest_mi

    price_gordon = max(0.0, safe_div(eq_gordon, shares))
    price_exit = max(0.0, safe_div(eq_exit, shares))
    price_dcf_blended = (price_gordon + price_exit) / 2.0

    # FCFE Valuation
    sum_pv_fcfe = sum(proj["pv_fcfe"])
    last_fcfe = proj["fcfe"][-1]
    df_ke_last = proj["discount_factor_ke"][-1]
    spread_ke = max(0.01, ke - g_term)
    tv_fcfe = last_fcfe * (1.0 + g_term) / spread_ke
    pv_tv_fcfe = tv_fcfe * df_ke_last
    eq_fcfe = sum_pv_fcfe + pv_tv_fcfe
    price_fcfe = max(0.0, safe_div(eq_fcfe, shares))

    dcf_summary = {
        "sum_pv_fcff": round(sum_pv_fcff, 2),
        "tv_gordon": round(tv_gordon, 2),
        "pv_tv_gordon": round(pv_tv_gordon, 2),
        "ev_gordon": round(ev_gordon, 2),
        "eq_gordon": round(eq_gordon, 2),
        "price_gordon": round(price_gordon, 2),
        "tv_exit": round(tv_exit, 2),
        "pv_tv_exit": round(pv_tv_exit, 2),
        "ev_exit": round(ev_exit, 2),
        "eq_exit": round(eq_exit, 2),
        "price_exit": round(price_exit, 2),
        "price_dcf_blended": round(price_dcf_blended, 2),
        "sum_pv_fcfe": round(sum_pv_fcfe, 2),
        "tv_fcfe": round(tv_fcfe, 2),
        "pv_tv_fcfe": round(pv_tv_fcfe, 2),
        "eq_fcfe": round(eq_fcfe, 2),
        "price_fcfe": round(price_fcfe, 2),
        "latest_debt": round(latest_debt, 2),
        "latest_cash": round(latest_cash, 2),
        "latest_mi": round(latest_mi, 2),
    }

    return {"years": years_lbl, "statements": proj, "dcf": dcf_summary}


def _compute_peer_comps(
    peers: List[Dict[str, Any]], hist: Dict[str, Any], mkt: Dict[str, Any]
) -> Dict[str, Any]:
    """Calculate peer averages, medians, and implied fair prices for the target company."""
    shares = max(mkt["shares"], 1e-4)
    latest_ni = hist["net_income"][-1]
    latest_ebitda = hist["ebitda"][-1]
    latest_rev = hist["revenue"][-1]
    latest_eq = hist["total_equity"][-1]
    latest_debt = hist["total_debt"][-1]
    latest_cash = hist["cash"][-1]
    latest_mi = hist["minority_interest"][-1]

    def stats(key: str, min_v: float = 0.01, max_v: float = 200.0) -> Tuple[float, float]:
        vals = [_s(p.get(key)) for p in peers if min_v <= _s(p.get(key)) <= max_v]
        if not vals:
            return 0.0, 0.0
        return round(float(np.mean(vals)), 2), round(float(np.median(vals)), 2)

    avg_pe, med_pe = stats("pe", 1.0, 150.0)
    avg_ev_eb, med_ev_eb = stats("ev_ebitda", 1.0, 80.0)
    avg_ev_rev, med_ev_rev = stats("ev_sales", 0.1, 50.0)
    avg_pb, med_pb = stats("pb", 0.1, 50.0)
    avg_roe, med_roe = stats("roe_pct", -50.0, 150.0)

    eps = safe_div(latest_ni, shares)
    bvps = safe_div(latest_eq, shares)

    imp_pe_med = max(0.0, eps * med_pe) if eps > 0 and med_pe > 0 else 0.0
    imp_pe_avg = max(0.0, eps * avg_pe) if eps > 0 and avg_pe > 0 else 0.0

    def ev_to_price(implied_ev: float) -> float:
        if implied_ev <= 0:
            return 0.0
        eq_val = implied_ev - latest_debt + latest_cash - latest_mi
        return max(0.0, safe_div(eq_val, shares))

    imp_ev_eb_med = ev_to_price(latest_ebitda * med_ev_eb) if latest_ebitda > 0 and med_ev_eb > 0 else 0.0
    imp_ev_eb_avg = ev_to_price(latest_ebitda * avg_ev_eb) if latest_ebitda > 0 and avg_ev_eb > 0 else 0.0

    imp_ev_rev_med = ev_to_price(latest_rev * med_ev_rev) if latest_rev > 0 and med_ev_rev > 0 else 0.0
    imp_pb_med = max(0.0, bvps * med_pb) if bvps > 0 and med_pb > 0 else 0.0

    valid_prices = [x for x in [imp_pe_med, imp_ev_eb_med, imp_ev_rev_med, imp_pb_med] if x > 0]
    primary_prices = [x for x in [imp_pe_med, imp_ev_eb_med] if x > 0]
    if primary_prices:
        blended_peer_price = sum(primary_prices) / len(primary_prices)
    elif valid_prices:
        blended_peer_price = sum(valid_prices) / len(valid_prices)
    else:
        blended_peer_price = mkt["cmp"]

    return {
        "peers": peers,
        "averages": {"pe": avg_pe, "ev_ebitda": avg_ev_eb, "ev_sales": avg_ev_rev, "pb": avg_pb, "roe_pct": avg_roe},
        "medians": {"pe": med_pe, "ev_ebitda": med_ev_eb, "ev_sales": med_ev_rev, "pb": med_pb, "roe_pct": med_roe},
        "implied_prices": {
            "pe_median": round(imp_pe_med, 2),
            "pe_average": round(imp_pe_avg, 2),
            "ev_ebitda_median": round(imp_ev_eb_med, 2),
            "ev_ebitda_average": round(imp_ev_eb_avg, 2),
            "ev_sales_median": round(imp_ev_rev_med, 2),
            "pb_median": round(imp_pb_med, 2),
            "blended_peer_price": round(blended_peer_price, 2),
        },
    }


def _compute_sensitivity(
    hist: Dict[str, Any],
    mkt: Dict[str, Any],
    base_assump: Dict[str, float],
    wacc_data: Dict[str, float],
    forecast_years: int,
) -> Dict[str, Any]:
    """Compute three 5x5 sensitivity matrices matching the Excel sensitivity sheet."""
    w0 = wacc_data["wacc"]
    g0 = base_assump["term_growth"]
    m0 = base_assump["ebitda_margin"]
    sg0 = base_assump["sales_growth"]
    ex0 = base_assump["exit_multiple"]

    wacc_vals = [round(max(0.04, w0 + d), 4) for d in (-0.02, -0.01, 0.0, 0.01, 0.02)]
    g_vals = [round(max(0.01, g0 + d), 4) for d in (-0.01, -0.005, 0.0, 0.005, 0.01)]
    margin_vals = [round(m0 + d, 4) for d in (-0.04, -0.02, 0.0, 0.02, 0.04)]
    sg_vals = [round(max(0.0, sg0 + d), 4) for d in (-0.04, -0.02, 0.0, 0.02, 0.04)]
    exit_vals = [round(max(4.0, ex0 + d), 2) for d in (-4.0, -2.0, 0.0, 2.0, 4.0)]

    # Matrix 1: WACC (rows) vs Terminal Growth (cols) -> Gordon DCF Price
    m1 = []
    for w in wacc_vals:
        row = []
        for g in g_vals:
            a_mod = dict(base_assump, term_growth=g)
            w_mod = dict(wacc_data, wacc=max(w, g + 0.01))
            res = _project_3_statements_and_dcf(hist, mkt, a_mod, w_mod, forecast_years)
            row.append(res["dcf"]["price_gordon"])
        m1.append(row)

    # Matrix 2: EBITDA Margin (rows) vs Sales Growth (cols) -> Blended DCF Price
    m2 = []
    for m in margin_vals:
        row = []
        for sg in sg_vals:
            a_mod = dict(base_assump, ebitda_margin=m, sales_growth=sg)
            res = _project_3_statements_and_dcf(hist, mkt, a_mod, wacc_data, forecast_years)
            row.append(res["dcf"]["price_dcf_blended"])
        m2.append(row)

    # Matrix 3: WACC (rows) vs Exit Multiple (cols) -> Exit Multiple DCF Price
    m3 = []
    for w in wacc_vals:
        row = []
        for ex in exit_vals:
            a_mod = dict(base_assump, exit_multiple=ex)
            w_mod = dict(wacc_data, wacc=w)
            res = _project_3_statements_and_dcf(hist, mkt, a_mod, w_mod, forecast_years)
            row.append(res["dcf"]["price_exit"])
        m3.append(row)

    return {
        "wacc_vs_g": {"rows": wacc_vals, "cols": g_vals, "matrix": m1},
        "margin_vs_growth": {"rows": margin_vals, "cols": sg_vals, "matrix": m2},
        "wacc_vs_exit": {"rows": wacc_vals, "cols": exit_vals, "matrix": m3},
    }


def _compute_health_and_reverse_dcf(
    hist: Dict[str, Any],
    mkt: Dict[str, Any],
    ratios: Dict[str, Any],
    base_assump: Dict[str, float],
    wacc_data: Dict[str, float],
    forecast_years: int,
) -> Dict[str, Any]:
    """Compute 8-Point Health & Cash Audit Scorecard and Reverse DCF implied growth."""
    cfo_ebitda = ratios["cfo_to_ebitda"][-1]
    fcf_latest = hist["fcf"][-1]
    fcf_3y_sum = sum(hist["fcf"][-3:])
    nd_ebitda = ratios["net_debt_to_ebitda"][-1]
    int_cov = ratios["interest_coverage"][-1]
    curr_ratio = ratios["current_ratio"][-1]
    ebitda_m_now = ratios["ebitda_margin"][-1]
    ebitda_m_prev = ratios["ebitda_margin"][-3] if len(ratios["ebitda_margin"]) >= 3 else ebitda_m_now
    roe_now = ratios["roe"][-1]
    ke = wacc_data["ke"]
    rev_cagr_3y = calc_cagr(hist["revenue"][-4], hist["revenue"][-1], 3)

    checks = [
        {
            "id": 1,
            "metric": "Cash Conversion (CFO / EBITDA)",
            "value": round(cfo_ebitda * 100.0, 1),
            "unit": "%",
            "threshold": ">= 70%",
            "passed": cfo_ebitda >= 0.70,
            "badge": "SAFE" if cfo_ebitda >= 0.70 else ("WATCH" if cfo_ebitda >= 0.45 else "RISK"),
            "note": "Measures how much accounting EBITDA converts into real operating cash.",
        },
        {
            "id": 2,
            "metric": "Free Cash Flow Generation",
            "value": round(fcf_latest, 1),
            "unit": "curr",
            "threshold": "> 0 (3Y FCF > 0)",
            "passed": fcf_latest > 0 and fcf_3y_sum > 0,
            "badge": "SAFE" if (fcf_latest > 0 and fcf_3y_sum > 0) else ("WATCH" if fcf_3y_sum > 0 else "RISK"),
            "note": "Positive FCF proves business funds CapEx internally without constant debt/equity raises.",
        },
        {
            "id": 3,
            "metric": "Leverage Safety (Net Debt / EBITDA)",
            "value": round(nd_ebitda, 2),
            "unit": "x",
            "threshold": "<= 3.0x",
            "passed": nd_ebitda <= 3.0,
            "badge": "SAFE" if nd_ebitda <= 2.5 else ("WATCH" if nd_ebitda <= 3.5 else "RISK"),
            "note": "Negative or low Net Debt / EBITDA signals a fortress balance sheet.",
        },
        {
            "id": 4,
            "metric": "Interest Coverage (EBIT / Interest)",
            "value": round(int_cov, 2),
            "unit": "x",
            "threshold": ">= 3.0x",
            "passed": int_cov >= 3.0 or hist["total_debt"][-1] <= 0.1,
            "badge": "SAFE" if (int_cov >= 3.0 or hist["total_debt"][-1] <= 0.1) else ("WATCH" if int_cov >= 1.5 else "RISK"),
            "note": "Ability to service annual interest obligations from operating profits.",
        },
        {
            "id": 5,
            "metric": "Short-Term Liquidity (Current Ratio)",
            "value": round(curr_ratio, 2),
            "unit": "x",
            "threshold": ">= 1.2x",
            "passed": curr_ratio >= 1.2,
            "badge": "SAFE" if curr_ratio >= 1.2 else ("WATCH" if curr_ratio >= 0.95 else "RISK"),
            "note": "Current assets cushion against near-term liabilities due within 12 months.",
        },
        {
            "id": 6,
            "metric": "Operating Margin Stability",
            "value": round(ebitda_m_now * 100.0, 1),
            "unit": "%",
            "threshold": "> 10% & stable",
            "passed": ebitda_m_now >= 0.10 and (ebitda_m_now - ebitda_m_prev) >= -0.03,
            "badge": "SAFE" if (ebitda_m_now >= 0.10 and (ebitda_m_now - ebitda_m_prev) >= -0.03) else ("WATCH" if ebitda_m_now > 0 else "RISK"),
            "note": "Healthy and resilient EBITDA margin relative to 2 years ago.",
        },
        {
            "id": 7,
            "metric": "Shareholder Value Creation (ROE vs Ke)",
            "value": round(roe_now * 100.0, 1),
            "unit": "%",
            "threshold": f"ROE >= {round(ke * 100, 1)}%",
            "passed": roe_now >= ke,
            "badge": "SAFE" if roe_now >= ke else ("WATCH" if roe_now > 0 else "RISK"),
            "note": "Company earns above its Cost of Equity, creating economic value.",
        },
        {
            "id": 8,
            "metric": "3-Year Revenue Growth Trajectory",
            "value": round(rev_cagr_3y * 100.0, 1),
            "unit": "%",
            "threshold": "> 5.0% CAGR",
            "passed": rev_cagr_3y >= 0.05,
            "badge": "SAFE" if rev_cagr_3y >= 0.05 else ("WATCH" if rev_cagr_3y >= 0.0 else "RISK"),
            "note": "Consistent multi-year top-line expansion.",
        },
    ]

    score = sum(1 for c in checks if c["passed"])

    # Reverse DCF: binary search sales_growth in [-0.25, 0.55] to match CMP using Gordon Growth DCF
    cmp = mkt["cmp"]
    lo, hi = -0.25, 0.55
    for _ in range(36):
        mid = (lo + hi) / 2.0
        a_try = dict(base_assump, sales_growth=mid)
        res = _project_3_statements_and_dcf(hist, mkt, a_try, wacc_data, forecast_years)
        p_mid = res["dcf"]["price_gordon"]
        if p_mid < cmp:
            lo = mid
        else:
            hi = mid
    implied_growth = round((lo + hi) / 2.0, 4)
    base_growth = base_assump["sales_growth"]

    if implied_growth > base_growth + 0.04:
        rev_dcf_note = (
            f"Market prices in {implied_growth*100:.1f}% annual growth vs {base_growth*100:.1f}% Base Case — "
            "expectations look aggressive."
        )
    elif implied_growth < base_growth - 0.04:
        rev_dcf_note = (
            f"Market only prices in {implied_growth*100:.1f}% annual growth vs {base_growth*100:.1f}% Base Case — "
            "stock implies a margin of safety."
        )
    else:
        rev_dcf_note = (
            f"Market prices in {implied_growth*100:.1f}% annual growth, closely aligned with Base Case ({base_growth*100:.1f}%)."
        )

    return {
        "score": score,
        "max_score": 8,
        "checks": checks,
        "reverse_dcf": {
            "cmp": cmp,
            "implied_growth_rate": implied_growth,
            "base_growth_rate": base_growth,
            "growth_gap": round(implied_growth - base_growth, 4),
            "interpretation": rev_dcf_note,
        },
    }


def run_valuation_model(raw: Dict[str, Any], forecast_years: int = 5) -> Dict[str, Any]:
    """
    Execute the full financial model across Base, Bull, and Bear scenarios,
    returning a unified structured dictionary used by the Web UI, Excel, and PDF generators.
    """
    fy = 10 if int(forecast_years) == 10 else 5
    hist = raw["historical"]
    mkt = raw["market"]
    meta = raw["meta"]
    peers = raw["peers"]

    assumptions = _derive_assumptions(raw)
    ratios = _compute_historical_ratios(hist)
    wacc_data = _compute_wacc(mkt, hist, assumptions["Base"])

    scenarios: Dict[str, Any] = {}
    for name in ("Base", "Bull", "Bear"):
        w_scen = _compute_wacc(mkt, hist, assumptions[name])
        scenarios[name] = _project_3_statements_and_dcf(hist, mkt, assumptions[name], w_scen, fy)

    peer_comps = _compute_peer_comps(peers, hist, mkt)
    sensitivity = _compute_sensitivity(hist, mkt, assumptions["Base"], wacc_data, fy)
    health_audit = _compute_health_and_reverse_dcf(hist, mkt, ratios, assumptions["Base"], wacc_data, fy)

    cmp = mkt["cmp"]
    dcf_price_base = scenarios["Base"]["dcf"]["price_dcf_blended"]
    dcf_price_bull = scenarios["Bull"]["dcf"]["price_dcf_blended"]
    dcf_price_bear = scenarios["Bear"]["dcf"]["price_dcf_blended"]
    peer_price = peer_comps["implied_prices"]["blended_peer_price"]

    has_peers = len(peers) >= 2 and peer_price > 0
    blended_fair_value = round(0.5 * dcf_price_base + 0.5 * peer_price, 2) if has_peers else round(dcf_price_base, 2)
    upside_pct = safe_div(blended_fair_value - cmp, cmp) * 100.0

    if upside_pct >= 15.0:
        verdict = "UNDERVALUED"
    elif upside_pct <= -10.0:
        verdict = "OVERVALUED"
    else:
        verdict = "FAIRLY VALUED"

    # Football field ranges (low, mid, high)
    pe_med = peer_comps["implied_prices"]["pe_median"]
    pe_avg = peer_comps["implied_prices"]["pe_average"]
    eb_med = peer_comps["implied_prices"]["ev_ebitda_median"]
    eb_avg = peer_comps["implied_prices"]["ev_ebitda_average"]

    football_field = [
        {
            "label": "52-Week Trading Range",
            "low": round(mkt["low_52w"], 2),
            "mid": round((mkt["low_52w"] + mkt["high_52w"]) / 2.0, 2),
            "high": round(mkt["high_52w"], 2),
        },
        {
            "label": "DCF (Gordon Growth)",
            "low": round(scenarios["Bear"]["dcf"]["price_gordon"], 2),
            "mid": round(scenarios["Base"]["dcf"]["price_gordon"], 2),
            "high": round(scenarios["Bull"]["dcf"]["price_gordon"], 2),
        },
        {
            "label": "DCF (Exit Multiple)",
            "low": round(scenarios["Bear"]["dcf"]["price_exit"], 2),
            "mid": round(scenarios["Base"]["dcf"]["price_exit"], 2),
            "high": round(scenarios["Bull"]["dcf"]["price_exit"], 2),
        },
        {
            "label": "Peer Comps (P/E)",
            "low": round(min(pe_med, pe_avg) * 0.9 if pe_med > 0 else 0.0, 2),
            "mid": round(pe_med, 2),
            "high": round(max(pe_med, pe_avg) * 1.1 if pe_med > 0 else 0.0, 2),
        },
        {
            "label": "Peer Comps (EV/EBITDA)",
            "low": round(min(eb_med, eb_avg) * 0.9 if eb_med > 0 else 0.0, 2),
            "mid": round(eb_med, 2),
            "high": round(max(eb_med, eb_avg) * 1.1 if eb_med > 0 else 0.0, 2),
        },
    ]

    # Historical CAGRs
    cagrs = {
        "rev_3y": round(calc_cagr(hist["revenue"][-4], hist["revenue"][-1], 3) * 100.0, 2),
        "rev_5y": round(calc_cagr(hist["revenue"][0], hist["revenue"][-1], 4) * 100.0, 2),
        "ebitda_3y": round(calc_cagr(hist["ebitda"][-4], hist["ebitda"][-1], 3) * 100.0, 2),
        "ebitda_5y": round(calc_cagr(hist["ebitda"][0], hist["ebitda"][-1], 4) * 100.0, 2),
        "ni_3y": round(calc_cagr(hist["net_income"][-4], hist["net_income"][-1], 3) * 100.0, 2),
        "ni_5y": round(calc_cagr(hist["net_income"][0], hist["net_income"][-1], 4) * 100.0, 2),
    }

    return {
        "meta": meta,
        "market": mkt,
        "forecast_years": fy,
        "historical": hist,
        "cagrs": cagrs,
        "assumptions": assumptions,
        "wacc": wacc_data,
        "ratios": ratios,
        "scenarios": scenarios,
        "peer_comps": peer_comps,
        "sensitivity": sensitivity,
        "health_audit": health_audit,
        "summary": {
            "cmp": cmp,
            "dcf_fair_price": round(dcf_price_base, 2),
            "dcf_bull_price": round(dcf_price_bull, 2),
            "dcf_bear_price": round(dcf_price_bear, 2),
            "peer_fair_price": round(peer_price, 2),
            "blended_fair_value": blended_fair_value,
            "upside_pct": round(upside_pct, 2),
            "verdict": verdict,
            "wacc_pct": round(wacc_data["wacc"] * 100.0, 2),
            "health_score": health_audit["score"],
            "health_max": 8,
            "football_field": football_field,
        },
    }
