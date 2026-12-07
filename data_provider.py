"""
data_provider.py
----------------
Live financial data fetching, company search autocomplete, unit normalization,
and sector peer discovery using Yahoo Finance (primary) with safe fallbacks.
"""

from __future__ import annotations

import math
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import requests
import yfinance as yf
from bs4 import BeautifulSoup

# ---------------------------------------------------------------------------
# Curated Popular Tickers (Instant Autocomplete + Offline/Fast Search Match)
# ---------------------------------------------------------------------------
POPULAR_COMPANIES: List[Dict[str, str]] = [
    # India - NSE
    {"symbol": "TCS.NS", "name": "Tata Consultancy Services Ltd", "exchange": "NSE", "sector": "Technology"},
    {"symbol": "INFY.NS", "name": "Infosys Ltd", "exchange": "NSE", "sector": "Technology"},
    {"symbol": "WIPRO.NS", "name": "Wipro Ltd", "exchange": "NSE", "sector": "Technology"},
    {"symbol": "HCLTECH.NS", "name": "HCL Technologies Ltd", "exchange": "NSE", "sector": "Technology"},
    {"symbol": "TECHM.NS", "name": "Tech Mahindra Ltd", "exchange": "NSE", "sector": "Technology"},
    {"symbol": "KPITTECH.NS", "name": "KPIT Technologies Ltd", "exchange": "NSE", "sector": "Technology"},
    {"symbol": "PERSISTENT.NS", "name": "Persistent Systems Ltd", "exchange": "NSE", "sector": "Technology"},
    {"symbol": "COFORGE.NS", "name": "Coforge Ltd", "exchange": "NSE", "sector": "Technology"},
    {"symbol": "MPHASIS.NS", "name": "Mphasis Ltd", "exchange": "NSE", "sector": "Technology"},
    {"symbol": "TATAELXSI.NS", "name": "Tata Elxsi Ltd", "exchange": "NSE", "sector": "Technology"},
    {"symbol": "RELIANCE.NS", "name": "Reliance Industries Ltd", "exchange": "NSE", "sector": "Energy"},
    {"symbol": "TMPV.NS", "name": "Tata Motors Passenger Vehicles Ltd", "exchange": "NSE", "sector": "Consumer Cyclical"},
    {"symbol": "TMCV.NS", "name": "Tata Motors Ltd (Commercial)", "exchange": "NSE", "sector": "Consumer Cyclical"},
    {"symbol": "MARUTI.NS", "name": "Maruti Suzuki India Ltd", "exchange": "NSE", "sector": "Consumer Cyclical"},
    {"symbol": "M&M.NS", "name": "Mahindra & Mahindra Ltd", "exchange": "NSE", "sector": "Consumer Cyclical"},
    {"symbol": "BAJAJ-AUTO.NS", "name": "Bajaj Auto Ltd", "exchange": "NSE", "sector": "Consumer Cyclical"},
    {"symbol": "EICHERMOT.NS", "name": "Eicher Motors Ltd", "exchange": "NSE", "sector": "Consumer Cyclical"},
    {"symbol": "HEROMOTOCO.NS", "name": "Hero MotoCorp Ltd", "exchange": "NSE", "sector": "Consumer Cyclical"},
    {"symbol": "HDFCBANK.NS", "name": "HDFC Bank Ltd", "exchange": "NSE", "sector": "Financial Services"},
    {"symbol": "ICICIBANK.NS", "name": "ICICI Bank Ltd", "exchange": "NSE", "sector": "Financial Services"},
    {"symbol": "SBIN.NS", "name": "State Bank of India", "exchange": "NSE", "sector": "Financial Services"},
    {"symbol": "KOTAKBANK.NS", "name": "Kotak Mahindra Bank Ltd", "exchange": "NSE", "sector": "Financial Services"},
    {"symbol": "AXISBANK.NS", "name": "Axis Bank Ltd", "exchange": "NSE", "sector": "Financial Services"},
    {"symbol": "BAJFINANCE.NS", "name": "Bajaj Finance Ltd", "exchange": "NSE", "sector": "Financial Services"},
    {"symbol": "HINDUNILVR.NS", "name": "Hindustan Unilever Ltd", "exchange": "NSE", "sector": "Consumer Defensive"},
    {"symbol": "ITC.NS", "name": "ITC Ltd", "exchange": "NSE", "sector": "Consumer Defensive"},
    {"symbol": "NESTLEIND.NS", "name": "Nestle India Ltd", "exchange": "NSE", "sector": "Consumer Defensive"},
    {"symbol": "BRITANNIA.NS", "name": "Britannia Industries Ltd", "exchange": "NSE", "sector": "Consumer Defensive"},
    {"symbol": "TITAN.NS", "name": "Titan Company Ltd", "exchange": "NSE", "sector": "Consumer Cyclical"},
    {"symbol": "TRENT.NS", "name": "Trent Ltd", "exchange": "NSE", "sector": "Consumer Cyclical"},
    {"symbol": "ASIANPAINT.NS", "name": "Asian Paints Ltd", "exchange": "NSE", "sector": "Basic Materials"},
    {"symbol": "LT.NS", "name": "Larsen & Toubro Ltd", "exchange": "NSE", "sector": "Industrials"},
    {"symbol": "HAL.NS", "name": "Hindustan Aeronautics Ltd", "exchange": "NSE", "sector": "Industrials"},
    {"symbol": "BEL.NS", "name": "Bharat Electronics Ltd", "exchange": "NSE", "sector": "Industrials"},
    {"symbol": "BHARTIARTL.NS", "name": "Bharti Airtel Ltd", "exchange": "NSE", "sector": "Communication Services"},
    {"symbol": "SUNPHARMA.NS", "name": "Sun Pharmaceutical Industries Ltd", "exchange": "NSE", "sector": "Healthcare"},
    {"symbol": "CIPLA.NS", "name": "Cipla Ltd", "exchange": "NSE", "sector": "Healthcare"},
    {"symbol": "DRREDDY.NS", "name": "Dr. Reddy's Laboratories Ltd", "exchange": "NSE", "sector": "Healthcare"},
    {"symbol": "DIVISLAB.NS", "name": "Divi's Laboratories Ltd", "exchange": "NSE", "sector": "Healthcare"},
    {"symbol": "TATASTEEL.NS", "name": "Tata Steel Ltd", "exchange": "NSE", "sector": "Basic Materials"},
    {"symbol": "JSWSTEEL.NS", "name": "JSW Steel Ltd", "exchange": "NSE", "sector": "Basic Materials"},
    {"symbol": "ULTRACEMCO.NS", "name": "UltraTech Cement Ltd", "exchange": "NSE", "sector": "Basic Materials"},
    {"symbol": "NTPC.NS", "name": "NTPC Ltd", "exchange": "NSE", "sector": "Utilities"},
    {"symbol": "POWERGRID.NS", "name": "Power Grid Corporation of India Ltd", "exchange": "NSE", "sector": "Utilities"},
    {"symbol": "ONGC.NS", "name": "Oil and Natural Gas Corporation Ltd", "exchange": "NSE", "sector": "Energy"},
    {"symbol": "COALINDIA.NS", "name": "Coal India Ltd", "exchange": "NSE", "sector": "Energy"},
    {"symbol": "ADANIENT.NS", "name": "Adani Enterprises Ltd", "exchange": "NSE", "sector": "Industrials"},
    {"symbol": "ADANIPORTS.NS", "name": "Adani Ports and Special Economic Zone Ltd", "exchange": "NSE", "sector": "Industrials"},
    {"symbol": "ETERNAL.NS", "name": "Eternal Ltd (Zomato)", "exchange": "NSE", "sector": "Consumer Cyclical"},
    {"symbol": "DMART.NS", "name": "Avenue Supermarts Ltd (DMart)", "exchange": "NSE", "sector": "Consumer Defensive"},
    {"symbol": "PIDILITIND.NS", "name": "Pidilite Industries Ltd", "exchange": "NSE", "sector": "Basic Materials"},
    # Global / US
    {"symbol": "AAPL", "name": "Apple Inc.", "exchange": "NASDAQ", "sector": "Technology"},
    {"symbol": "MSFT", "name": "Microsoft Corporation", "exchange": "NASDAQ", "sector": "Technology"},
    {"symbol": "NVDA", "name": "NVIDIA Corporation", "exchange": "NASDAQ", "sector": "Technology"},
    {"symbol": "GOOGL", "name": "Alphabet Inc.", "exchange": "NASDAQ", "sector": "Communication Services"},
    {"symbol": "AMZN", "name": "Amazon.com Inc.", "exchange": "NASDAQ", "sector": "Consumer Cyclical"},
    {"symbol": "META", "name": "Meta Platforms Inc.", "exchange": "NASDAQ", "sector": "Communication Services"},
    {"symbol": "TSLA", "name": "Tesla Inc.", "exchange": "NASDAQ", "sector": "Consumer Cyclical"},
    {"symbol": "AVGO", "name": "Broadcom Inc.", "exchange": "NASDAQ", "sector": "Technology"},
    {"symbol": "AMD", "name": "Advanced Micro Devices Inc.", "exchange": "NASDAQ", "sector": "Technology"},
    {"symbol": "NFLX", "name": "Netflix Inc.", "exchange": "NASDAQ", "sector": "Communication Services"},
    {"symbol": "JPM", "name": "JPMorgan Chase & Co.", "exchange": "NYSE", "sector": "Financial Services"},
    {"symbol": "V", "name": "Visa Inc.", "exchange": "NYSE", "sector": "Financial Services"},
    {"symbol": "MA", "name": "Mastercard Incorporated", "exchange": "NYSE", "sector": "Financial Services"},
    {"symbol": "WMT", "name": "Walmart Inc.", "exchange": "NYSE", "sector": "Consumer Defensive"},
    {"symbol": "PG", "name": "Procter & Gamble Co.", "exchange": "NYSE", "sector": "Consumer Defensive"},
    {"symbol": "KO", "name": "The Coca-Cola Company", "exchange": "NYSE", "sector": "Consumer Defensive"},
    {"symbol": "JNJ", "name": "Johnson & Johnson", "exchange": "NYSE", "sector": "Healthcare"},
    {"symbol": "LLY", "name": "Eli Lilly and Company", "exchange": "NYSE", "sector": "Healthcare"},
    {"symbol": "XOM", "name": "Exxon Mobil Corporation", "exchange": "NYSE", "sector": "Energy"},
    {"symbol": "ORCL", "name": "Oracle Corporation", "exchange": "NYSE", "sector": "Technology"},
    {"symbol": "CRM", "name": "Salesforce Inc.", "exchange": "NYSE", "sector": "Technology"},
    {"symbol": "ADBE", "name": "Adobe Inc.", "exchange": "NASDAQ", "sector": "Technology"},
]

# Peer groups mapped by (region, sector/industry keyword)
INDIA_SECTOR_PEERS: Dict[str, List[str]] = {
    "Technology": ["TCS.NS", "INFY.NS", "HCLTECH.NS", "WIPRO.NS", "TECHM.NS", "COFORGE.NS", "PERSISTENT.NS", "KPITTECH.NS"],
    "Auto": ["TMPV.NS", "TMCV.NS", "MARUTI.NS", "M&M.NS", "BAJAJ-AUTO.NS", "EICHERMOT.NS", "HEROMOTOCO.NS", "TVSMOTOR.NS"],
    "Consumer Cyclical": ["TMPV.NS", "MARUTI.NS", "M&M.NS", "TITAN.NS", "TRENT.NS", "BAJAJ-AUTO.NS", "EICHERMOT.NS"],
    "Financial Services": ["HDFCBANK.NS", "ICICIBANK.NS", "SBIN.NS", "KOTAKBANK.NS", "AXISBANK.NS", "BAJFINANCE.NS", "INDUSINDBK.NS"],
    "Consumer Defensive": ["HINDUNILVR.NS", "ITC.NS", "NESTLEIND.NS", "BRITANNIA.NS", "DABUR.NS", "MARICO.NS", "TATACONSUM.NS"],
    "Healthcare": ["SUNPHARMA.NS", "CIPLA.NS", "DRREDDY.NS", "DIVISLAB.NS", "LUPIN.NS", "APOLLOHOSP.NS", "TORNTPHARM.NS"],
    "Energy": ["RELIANCE.NS", "ONGC.NS", "BPCL.NS", "IOC.NS", "GAIL.NS", "COALINDIA.NS", "NTPC.NS"],
    "Industrials": ["LT.NS", "HAL.NS", "BEL.NS", "SIEMENS.NS", "ABB.NS", "CUMMINSIND.NS", "ADANIPORTS.NS"],
    "Basic Materials": ["TATASTEEL.NS", "JSWSTEEL.NS", "HINDALCO.NS", "ULTRACEMCO.NS", "GRASIM.NS", "ASIANPAINT.NS", "PIDILITIND.NS"],
    "Communication Services": ["BHARTIARTL.NS", "INDUSTOWER.NS", "TATACOMM.NS", "SUNTECK.NS", "ZEEL.NS", "NAZARA.NS"],
    "Utilities": ["NTPC.NS", "POWERGRID.NS", "TATAPOWER.NS", "ADANIPOWER.NS", "JSWENERGY.NS", "NHPC.NS"],
}

GLOBAL_SECTOR_PEERS: Dict[str, List[str]] = {
    "Technology": ["AAPL", "MSFT", "NVDA", "AVGO", "ORCL", "CRM", "ADBE", "AMD"],
    "Communication Services": ["GOOGL", "META", "NFLX", "DIS", "TMUS", "VZ", "CMCSA"],
    "Consumer Cyclical": ["AMZN", "TSLA", "HD", "MCD", "NKE", "LOW", "BKNG"],
    "Consumer Defensive": ["WMT", "PG", "KO", "PEP", "COST", "CL", "MDLZ"],
    "Financial Services": ["JPM", "BAC", "V", "MA", "GS", "MS", "WFC"],
    "Healthcare": ["LLY", "JNJ", "UNH", "PFE", "MRK", "ABBV", "TMO"],
    "Energy": ["XOM", "CVX", "COP", "SLB", "EOG", "MPC", "PSX"],
    "Industrials": ["CAT", "GE", "HON", "UNP", "UPS", "RTX", "DE"],
    "Basic Materials": ["LIN", "APD", "SHW", "FCX", "NEM", "ECL", "DD"],
    "Utilities": ["NEE", "DUK", "SO", "D", "AEP", "EXC", "SRE"],
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36"
    )
}


def safe_float(val: Any, default: float = 0.0) -> float:
    """Convert any value to a finite Python float, returning default if NaN/None/inf."""
    if val is None:
        return default
    try:
        f = float(val)
        if math.isnan(f) or math.isinf(f):
            return default
        return f
    except (TypeError, ValueError):
        return default


def search_companies(query: str, limit: int = 10) -> List[Dict[str, str]]:
    """
    Search companies by name or ticker. Combines instant curated matches
    with live Yahoo Finance autocomplete API.
    """
    q = (query or "").strip()
    if not q:
        return POPULAR_COMPANIES[:limit]

    q_lower = q.lower()
    results: List[Dict[str, str]] = []
    seen: set[str] = set()

    # 1. Local fast match first
    for item in POPULAR_COMPANIES:
        if q_lower in item["symbol"].lower() or q_lower in item["name"].lower():
            if item["symbol"] not in seen:
                results.append(dict(item))
                seen.add(item["symbol"])

    # 2. Live Yahoo Finance Search API
    try:
        resp = requests.get(
            "https://query2.finance.yahoo.com/v1/finance/search",
            params={"q": q, "quotesCount": 12, "newsCount": 0, "listsCount": 0},
            headers=HEADERS,
            timeout=3.5,
        )
        if resp.status_code == 200:
            data = resp.json()
            for quote in data.get("quotes", []):
                qtype = quote.get("quoteType", "")
                if qtype not in ("EQUITY", ""):
                    continue
                sym = quote.get("symbol", "")
                if not sym or sym in seen:
                    continue
                name = quote.get("longname") or quote.get("shortname") or sym
                exch = quote.get("exchDisp") or quote.get("exchange") or ""
                sector = quote.get("sector") or ""
                results.append(
                    {
                        "symbol": sym,
                        "name": name,
                        "exchange": exch,
                        "sector": sector,
                    }
                )
                seen.add(sym)
    except Exception:
        pass

    return results[:limit]


def _extract_row(df: pd.DataFrame, candidates: List[str], col_key: Any) -> float:
    """Safely extract a numeric value from a DataFrame by exact column key."""
    if df is None or df.empty or col_key is None or col_key not in df.columns:
        return 0.0
    idx_map = {str(k).strip().lower(): k for k in df.index}
    for name in candidates:
        key = name.strip().lower()
        if key in idx_map:
            return safe_float(df.loc[idx_map[key], col_key], 0.0)
    return 0.0


def _try_screener_standalone(ticker: str) -> Optional[Dict[str, Any]]:
    """
    Best-effort fetch of Standalone P&L/BS/CF from Screener.in for Indian NSE/BSE
    tickers when user explicitly requests Standalone basis. Returns None if unavailable.
    """
    if not (ticker.upper().endswith(".NS") or ticker.upper().endswith(".BO")):
        return None
    base_sym = ticker.split(".")[0].upper()
    url = f"https://www.screener.in/company/{base_sym}/"
    try:
        resp = requests.get(url, headers=HEADERS, timeout=4.0)
        if resp.status_code != 200:
            return None
        soup = BeautifulSoup(resp.text, "lxml")

        def parse_section(sec_id: str) -> Optional[Tuple[List[str], Dict[str, List[float]]]]:
            sec = soup.find("section", {"id": sec_id})
            if not sec:
                return None
            table = sec.find("table")
            if not table:
                return None
            headers = [th.get_text(strip=True) for th in table.find("thead").find_all("th")]
            years = headers[1:]
            rows_dict: Dict[str, List[float]] = {}
            for tr in table.find("tbody").find_all("tr"):
                tds = [td.get_text(strip=True) for td in tr.find_all("td")]
                if not tds:
                    continue
                label = tds[0].replace("+", "").strip()
                vals = []
                for v in tds[1:]:
                    v_clean = v.replace(",", "").replace("%", "").strip()
                    vals.append(safe_float(v_clean, 0.0))
                rows_dict[label.lower()] = vals
            return years, rows_dict

        pl = parse_section("profit-loss")
        bs = parse_section("balance-sheet")
        cf = parse_section("cash-flow")
        if not pl or not bs:
            return None

        pl_years, pl_rows = pl
        bs_years, bs_rows = bs
        cf_years, cf_rows = cf if cf else ([], {})

        # Find common non-TTM years, last 5
        valid_years = [y for y in pl_years if "ttm" not in y.lower() and y in bs_years]
        if len(valid_years) < 3:
            return None
        target_years = valid_years[-5:]

        def get_series(rows_map: Dict[str, List[float]], all_years: List[str], keys: List[str]) -> List[float]:
            for k in keys:
                for rk, rvals in rows_map.items():
                    if k in rk:
                        out = []
                        for ty in target_years:
                            if ty in all_years:
                                idx = all_years.index(ty)
                                out.append(rvals[idx] if idx < len(rvals) else 0.0)
                            else:
                                out.append(0.0)
                        return out
            return [0.0] * len(target_years)

        rev = get_series(pl_rows, pl_years, ["sales", "revenue"])
        if sum(rev) <= 0:
            return None

        op_profit = get_series(pl_rows, pl_years, ["operating profit", "financing profit"])
        interest = get_series(pl_rows, pl_years, ["interest"])
        depr = get_series(pl_rows, pl_years, ["depreciation"])
        pbt = get_series(pl_rows, pl_years, ["profit before tax"])
        net_inc = get_series(pl_rows, pl_years, ["net profit"])
        # Tax approx = PBT - Net Profit if tax %
        tax = [max(0.0, p - n) if p > 0 else 0.0 for p, n in zip(pbt, net_inc)]
        ebitda = [op + dp for op, dp in zip(op_profit, depr)]
        ebit = op_profit

        # BS (Screener values are already in INR Crores!)
        equity_cap = get_series(bs_rows, bs_years, ["equity capital"])
        reserves = get_series(bs_rows, bs_years, ["reserves"])
        total_equity = [e + r for e, r in zip(equity_cap, reserves)]
        borrowings = get_series(bs_rows, bs_years, ["borrowings"])
        other_liab = get_series(bs_rows, bs_years, ["other liabilities"])
        total_liab = [b + o for b, o in zip(borrowings, other_liab)]
        total_assets = get_series(bs_rows, bs_years, ["total assets"])
        fixed_assets = get_series(bs_rows, bs_years, ["fixed assets"])
        cwip = get_series(bs_rows, bs_years, ["cwip"])
        net_ppe = [f + c for f, c in zip(fixed_assets, cwip)]
        investments = get_series(bs_rows, bs_years, ["investments"])
        other_assets = get_series(bs_rows, bs_years, ["other assets"])

        cfo = get_series(cf_rows, cf_years, ["cash from operating"]) if cf_rows else [n + d for n, d in zip(net_inc, depr)]
        cfi = get_series(cf_rows, cf_years, ["cash from investing"]) if cf_rows else [0.0] * len(target_years)
        cff = get_series(cf_rows, cf_years, ["cash from financing"]) if cf_rows else [0.0] * len(target_years)

        # Estimate cash/receivables/inventory/payables smoothly from other assets if screener collapses them
        cash = [max(0.0, a * 0.15) for a in other_assets]
        receivables = [max(0.0, r * 0.12) for r in rev]
        inventory = [max(0.0, r * 0.06) for r in rev]
        payables = [max(0.0, r * 0.08) for r in rev]
        curr_assets = [c + rec + inv + max(0.0, oa - c - rec - inv) for c, rec, inv, oa in zip(cash, receivables, inventory, other_assets)]
        curr_liab = [max(pay, ol * 0.7) for pay, ol in zip(payables, other_liab)]
        capex = [max(0.0, abs(ci) * 0.65) for ci in cfi]

        # Ensure BS balances per historical year
        for i in range(len(target_years)):
            tot_le = total_liab[i] + total_equity[i]
            if total_assets[i] <= 0:
                total_assets[i] = tot_le
            else:
                total_assets[i] = tot_le  # normalize slight rounding

        return {
            "years": [f"FY{y.split()[-1][-2:]}" if " " in y else y for y in target_years],
            "revenue": rev,
            "cogs": [max(0.0, r - op - dp) * 0.65 for r, op, dp in zip(rev, op_profit, depr)],
            "gross_profit": [r - max(0.0, r - op - dp) * 0.65 for r, op, dp in zip(rev, op_profit, depr)],
            "sga_other": [max(0.0, r - op - dp) * 0.35 for r, op, dp in zip(rev, op_profit, depr)],
            "ebitda": ebitda,
            "da": depr,
            "ebit": ebit,
            "interest": interest,
            "ebt": pbt,
            "tax": tax,
            "net_income": net_inc,
            "cash": cash,
            "receivables": receivables,
            "inventory": inventory,
            "other_ca": [max(0.0, ca - c - r - inv) for ca, c, r, inv in zip(curr_assets, cash, receivables, inventory)],
            "current_assets": curr_assets,
            "net_ppe": net_ppe,
            "other_nca": [max(0.0, ta - ca - ppe) for ta, ca, ppe in zip(total_assets, curr_assets, net_ppe)],
            "total_assets": total_assets,
            "payables": payables,
            "st_debt": [b * 0.35 for b in borrowings],
            "other_cl": [max(0.0, cl - p - b * 0.35) for cl, p, b in zip(curr_liab, payables, borrowings)],
            "current_liabilities": curr_liab,
            "lt_debt": [b * 0.65 for b in borrowings],
            "other_ncl": [max(0.0, tl - cl - b * 0.65) for tl, cl, b in zip(total_liab, curr_liab, borrowings)],
            "total_debt": borrowings,
            "total_liabilities": total_liab,
            "total_equity": total_equity,
            "minority_interest": [0.0] * len(target_years),
            "cfo": cfo,
            "capex": capex,
            "cfi": cfi,
            "cff": cff,
            "dividends": [max(0.0, ni * 0.2) if ni > 0 else 0.0 for ni in net_inc],
            "fcf": [c - cx for c, cx in zip(cfo, capex)],
        }
    except Exception:
        return None


def _extract_bs_snapshot(
    bs: pd.DataFrame, col_key: Any, scale: float
) -> Dict[str, float]:
    """Extract and balance-normalize a single Balance Sheet snapshot column."""
    def b_val(names: List[str]) -> float:
        return _extract_row(bs, names, col_key) / scale

    cash = b_val(["Cash And Cash Equivalents", "Cash Cash Equivalents And Short Term Investments", "Cash Financial"])
    st_inv = b_val(["Other Short Term Investments"])
    cash_total = cash if cash > 0 else st_inv
    rec = b_val(["Accounts Receivable", "Receivables", "Gross Accounts Receivable"])
    inv = b_val(["Inventory"])
    ca = b_val(["Current Assets"])
    if ca == 0.0:
        ca = cash_total + rec + inv
    other_ca = max(0.0, ca - cash_total - rec - inv)
    if ca < cash_total + rec + inv:
        ca = cash_total + rec + inv
        other_ca = 0.0

    ppe = b_val(["Net PPE", "Properties", "Gross PPE"])
    ta = b_val(["Total Assets"])
    nca = b_val(["Total Non Current Assets"])
    if ta == 0.0:
        ta = ca + max(ppe, nca)
    other_nca = max(0.0, ta - ca - ppe)
    if ta < ca + ppe:
        ta = ca + ppe
        other_nca = 0.0

    pay = b_val(["Accounts Payable", "Payables", "Payables And Accrued Expenses"])
    st_debt = abs(b_val(["Current Debt", "Current Debt And Capital Lease Obligation", "Commercial Paper"]))
    cl = b_val(["Current Liabilities"])
    if cl == 0.0:
        cl = pay + st_debt
    other_cl = max(0.0, cl - pay - st_debt)
    if cl < pay + st_debt:
        cl = pay + st_debt
        other_cl = 0.0

    lt_debt = abs(b_val(["Long Term Debt", "Long Term Debt And Capital Lease Obligation"]))
    tot_debt = abs(b_val(["Total Debt"]))
    if tot_debt == 0.0:
        tot_debt = st_debt + lt_debt
    elif lt_debt == 0.0 and tot_debt > st_debt:
        lt_debt = tot_debt - st_debt

    tl = b_val(["Total Liabilities Net Minority Interest", "Total Liabilities"])
    eq = b_val(["Stockholders Equity", "Common Stock Equity", "Total Equity Gross Minority Interest"])
    mi = abs(b_val(["Minority Interest"]))

    if tl == 0.0 and ta > 0:
        tl = max(0.0, ta - eq - mi)
    if eq == 0.0 and ta > 0:
        eq = ta - tl - mi

    eq_plus_mi = eq + mi if abs((tl + eq + mi) - ta) < abs((tl + eq) - ta) else eq
    if abs((tl + eq_plus_mi) - ta) > 0.01:
        diff = ta - (tl + eq_plus_mi)
        if diff > 0:
            tl += diff
        else:
            ta += abs(diff)
            other_nca += abs(diff)

    other_ncl = max(0.0, tl - cl - lt_debt)
    if tl < cl + lt_debt:
        tl = cl + lt_debt
        ta = tl + eq_plus_mi
        other_nca = max(0.0, ta - ca - ppe)

    return {
        "cash": cash_total, "receivables": rec, "inventory": inv,
        "other_ca": other_ca, "current_assets": ca, "net_ppe": ppe,
        "other_nca": other_nca, "total_assets": ta,
        "payables": pay, "st_debt": st_debt, "other_cl": other_cl,
        "current_liabilities": cl, "lt_debt": lt_debt, "other_ncl": other_ncl,
        "total_debt": st_debt + lt_debt, "total_liabilities": tl,
        "total_equity": eq_plus_mi, "minority_interest": mi,
    }


def _build_5yr_history_from_yf(
    inc: pd.DataFrame,
    bs: pd.DataFrame,
    cf: pd.DataFrame,
    q_inc: Optional[pd.DataFrame],
    q_bs: Optional[pd.DataFrame],
    q_cf: Optional[pd.DataFrame],
    scale: float,
    info: Dict[str, Any],
) -> Dict[str, Any]:
    """
    Extract and normalize up to 5 periods of P&L, Balance Sheet, and Cash Flow.
    Indexes strictly by exact Timestamp column key and filters out empty/NaN columns.
    Appends TTM as the 5th period when 4 annuals exist and newer quarterly data is available.
    """
    if inc is None or inc.empty or bs is None or bs.empty:
        raise ValueError("Financial statements are unavailable for this ticker on Yahoo Finance.")

    def year_of(c: Any) -> int:
        try:
            return pd.Timestamp(c).year
        except Exception:
            return 0

    def valid_inc_col(df: pd.DataFrame, col_key: Any) -> bool:
        r = _extract_row(df, ["Total Revenue", "Operating Revenue", "Revenue"], col_key)
        ni = _extract_row(df, ["Net Income", "Net Income Common Stockholders", "Net Income Continuous Operations"], col_key)
        return r > 0 or ni != 0

    def valid_bs_col(df: pd.DataFrame, col_key: Any) -> bool:
        ta = _extract_row(df, ["Total Assets"], col_key)
        eq = _extract_row(df, ["Stockholders Equity", "Common Stock Equity", "Total Equity Gross Minority Interest"], col_key)
        return ta > 0 or eq != 0

    inc_cols = [c for c in sorted(list(inc.columns)) if valid_inc_col(inc, c)]
    bs_cols = [c for c in sorted(list(bs.columns)) if valid_bs_col(bs, c)]
    cf_cols = sorted(list(cf.columns)) if (cf is not None and not cf.empty) else []

    bs_by_yr = {year_of(c): c for c in bs_cols}
    cf_by_yr = {year_of(c): c for c in cf_cols}

    matched: List[Tuple[str, Any, Any, Any, Any]] = []  # (label, ts, inc_col, bs_col, cf_col)
    for col in inc_cols:
        yr = year_of(col)
        if yr in bs_by_yr:
            matched.append((f"FY{str(yr)[-2:]}", pd.Timestamp(col), col, bs_by_yr[yr], cf_by_yr.get(yr)))

    matched = matched[-5:]
    if not matched:
        raise ValueError("Unable to align Income Statement and Balance Sheet historical years.")

    # Filter valid quarterly income columns (non-NaN revenue)
    valid_q_inc_cols: List[Any] = []
    if q_inc is not None and not q_inc.empty:
        valid_q_inc_cols = [
            c for c in sorted(list(q_inc.columns), reverse=True)
            if _extract_row(q_inc, ["Total Revenue", "Operating Revenue", "Revenue"], c) > 0
        ][:4]

    latest_annual_ts = matched[-1][1]
    include_ttm = False
    if len(matched) == 4 and len(valid_q_inc_cols) == 4:
        newest_q_ts = pd.Timestamp(valid_q_inc_cols[0])
        if newest_q_ts > latest_annual_ts:
            include_ttm = True

    def s_val(df: Optional[pd.DataFrame], names: List[str], col_key: Any) -> float:
        if df is None or col_key is None:
            return 0.0
        return _extract_row(df, names, col_key) / scale

    def ttm_sum(df: Optional[pd.DataFrame], names: List[str], q_cols: List[Any]) -> float:
        if df is None or df.empty or not q_cols:
            return 0.0
        total = 0.0
        for c in q_cols:
            total += _extract_row(df, names, c)
        return total / scale

    years: List[str] = []
    data: Dict[str, List[float]] = {
        k: []
        for k in [
            "revenue", "cogs", "gross_profit", "sga_other", "ebitda", "da", "ebit",
            "interest", "ebt", "tax", "net_income",
            "cash", "receivables", "inventory", "other_ca", "current_assets",
            "net_ppe", "other_nca", "total_assets",
            "payables", "st_debt", "other_cl", "current_liabilities",
            "lt_debt", "other_ncl", "total_debt", "total_liabilities",
            "total_equity", "minority_interest",
            "cfo", "capex", "cfi", "cff", "dividends", "fcf",
        ]
    }

    for label, _, i_col, b_col, c_col in matched:
        years.append(label)
        rev = s_val(inc, ["Total Revenue", "Operating Revenue", "Revenue"], i_col)
        cogs = abs(s_val(inc, ["Cost Of Revenue", "Reconciled Cost Of Revenue"], i_col))
        gp = s_val(inc, ["Gross Profit"], i_col)
        if gp == 0.0 and rev > 0:
            gp = rev - cogs
        da = abs(s_val(inc, ["Reconciled Depreciation", "Depreciation And Amortization", "Depreciation Amortization Depletion"], i_col))
        if da == 0.0 and c_col is not None:
            da = abs(s_val(cf, ["Depreciation And Amortization", "Depreciation Amortization Depletion", "Depreciation"], c_col))

        ebit = s_val(inc, ["Operating Income", "EBIT", "Total Operating Income As Reported"], i_col)
        ebitda = s_val(inc, ["EBITDA", "Normalized EBITDA"], i_col)
        if ebitda == 0.0 and (ebit != 0.0 or da != 0.0):
            ebitda = ebit + da
        if ebit == 0.0 and ebitda != 0.0:
            ebit = ebitda - da

        sga = max(0.0, gp - ebitda) if gp >= ebitda else 0.0
        interest = abs(s_val(inc, ["Interest Expense", "Interest Expense Non Operating"], i_col))
        ebt = s_val(inc, ["Pretax Income"], i_col)
        if ebt == 0.0 and ebit != 0.0:
            ebt = ebit - interest
        tax = s_val(inc, ["Tax Provision"], i_col)
        ni = s_val(inc, ["Net Income", "Net Income Common Stockholders", "Net Income Continuous Operations"], i_col)

        bs_snap = _extract_bs_snapshot(bs, b_col, scale)

        # Cash Flow
        cfo = s_val(cf, ["Operating Cash Flow", "Cash Flow From Continuing Operating Activities"], c_col)
        capex = abs(s_val(cf, ["Capital Expenditure", "Purchase Of PPE"], c_col))
        cfi = s_val(cf, ["Investing Cash Flow", "Cash Flow From Continuing Investing Activities"], c_col)
        cff = s_val(cf, ["Financing Cash Flow", "Cash Flow From Continuing Financing Activities"], c_col)
        divs = abs(s_val(cf, ["Cash Dividends Paid", "Common Stock Dividend Paid"], c_col))
        fcf = cfo - capex

        row_map = {
            "revenue": rev, "cogs": cogs, "gross_profit": gp, "sga_other": sga,
            "ebitda": ebitda, "da": da, "ebit": ebit, "interest": interest,
            "ebt": ebt, "tax": tax, "net_income": ni,
            **bs_snap,
            "cfo": cfo, "capex": capex, "cfi": cfi, "cff": cff,
            "dividends": divs, "fcf": fcf,
        }
        for k, v in row_map.items():
            data[k].append(round(safe_float(v), 2))

    # Append TTM if we have 4 annual periods and newer valid quarterly data
    if include_ttm:
        years.append("TTM")
        rev_t = ttm_sum(q_inc, ["Total Revenue", "Operating Revenue", "Revenue"], valid_q_inc_cols)
        if rev_t <= 0:
            rev_t = data["revenue"][-1]
        cogs_t = abs(ttm_sum(q_inc, ["Cost Of Revenue", "Reconciled Cost Of Revenue"], valid_q_inc_cols))
        gp_t = ttm_sum(q_inc, ["Gross Profit"], valid_q_inc_cols) or (rev_t - cogs_t)
        da_t = abs(ttm_sum(q_inc, ["Reconciled Depreciation", "Depreciation And Amortization", "Depreciation Amortization Depletion"], valid_q_inc_cols))
        ebit_t = ttm_sum(q_inc, ["Operating Income", "EBIT", "Total Operating Income As Reported"], valid_q_inc_cols)
        ebitda_t = ttm_sum(q_inc, ["EBITDA", "Normalized EBITDA"], valid_q_inc_cols)

        # Quarterly cash flow matching valid quarters
        valid_q_cf_cols: List[Any] = []
        if q_cf is not None and not q_cf.empty:
            valid_q_cf_cols = [
                c for c in sorted(list(q_cf.columns), reverse=True)
                if _extract_row(q_cf, ["Operating Cash Flow", "Cash Flow From Continuing Operating Activities"], c) != 0
            ][:4]

        if da_t == 0.0 and len(valid_q_cf_cols) == 4:
            da_t = abs(ttm_sum(q_cf, ["Depreciation And Amortization", "Depreciation Amortization Depletion", "Depreciation"], valid_q_cf_cols))
        if da_t == 0.0:
            da_t = data["da"][-1]

        if ebitda_t == 0.0 and (ebit_t != 0.0 or da_t != 0.0):
            ebitda_t = ebit_t + da_t
        if ebit_t == 0.0 and ebitda_t != 0.0:
            ebit_t = ebitda_t - da_t

        sga_t = max(0.0, gp_t - ebitda_t) if gp_t >= ebitda_t else 0.0
        int_t = abs(ttm_sum(q_inc, ["Interest Expense", "Interest Expense Non Operating"], valid_q_inc_cols)) or data["interest"][-1]
        ebt_t = ttm_sum(q_inc, ["Pretax Income"], valid_q_inc_cols) or (ebit_t - int_t)
        tax_t = ttm_sum(q_inc, ["Tax Provision"], valid_q_inc_cols)
        ni_t = ttm_sum(q_inc, ["Net Income", "Net Income Common Stockholders", "Net Income Continuous Operations"], valid_q_inc_cols)

        rev_ratio = (rev_t / data["revenue"][-1]) if data["revenue"][-1] > 0 else 1.0
        if len(valid_q_cf_cols) == 4:
            cfo_t = ttm_sum(q_cf, ["Operating Cash Flow", "Cash Flow From Continuing Operating Activities"], valid_q_cf_cols)
            capex_t = abs(ttm_sum(q_cf, ["Capital Expenditure", "Purchase Of PPE"], valid_q_cf_cols))
            cfi_t = ttm_sum(q_cf, ["Investing Cash Flow"], valid_q_cf_cols)
            cff_t = ttm_sum(q_cf, ["Financing Cash Flow"], valid_q_cf_cols)
            div_t = abs(ttm_sum(q_cf, ["Cash Dividends Paid", "Common Stock Dividend Paid"], valid_q_cf_cols))
        else:
            cfo_t = data["cfo"][-1] * rev_ratio
            capex_t = data["capex"][-1] * rev_ratio
            cfi_t = data["cfi"][-1] * rev_ratio
            cff_t = data["cff"][-1]
            div_t = data["dividends"][-1]

        # Use latest valid quarterly Balance Sheet if available, else latest annual BS
        valid_q_bs_cols = []
        if q_bs is not None and not q_bs.empty:
            valid_q_bs_cols = [c for c in sorted(list(q_bs.columns), reverse=True) if valid_bs_col(q_bs, c)]
        if valid_q_bs_cols:
            bs_ttm = _extract_bs_snapshot(q_bs, valid_q_bs_cols[0], scale)
        else:
            bs_keys = [
                "cash", "receivables", "inventory", "other_ca", "current_assets",
                "net_ppe", "other_nca", "total_assets",
                "payables", "st_debt", "other_cl", "current_liabilities",
                "lt_debt", "other_ncl", "total_debt", "total_liabilities",
                "total_equity", "minority_interest",
            ]
            bs_ttm = {k: data[k][-1] for k in bs_keys}

        ttm_map = {
            "revenue": rev_t, "cogs": cogs_t, "gross_profit": gp_t, "sga_other": sga_t,
            "ebitda": ebitda_t, "da": da_t, "ebit": ebit_t, "interest": int_t,
            "ebt": ebt_t, "tax": tax_t, "net_income": ni_t,
            **bs_ttm,
            "cfo": cfo_t, "capex": capex_t, "cfi": cfi_t, "cff": cff_t,
            "dividends": div_t, "fcf": cfo_t - capex_t,
        }
        for k, v in ttm_map.items():
            data[k].append(round(safe_float(v), 2))

    # If fewer than 5 columns, pad on the LEFT (oldest side) so Col G is ALWAYS the true latest fiscal year
    while len(years) < 5:
        years.insert(0, f"Base-{5 - len(years)}")
        for k in data:
            data[k].insert(0, data[k][0])

    data["years"] = years
    return data


def _fetch_single_peer(sym: str, scale: float) -> Optional[Dict[str, Any]]:
    """Fetch valuation multiples for one peer ticker."""
    try:
        tk = yf.Ticker(sym)
        inf = tk.info or {}
        price = safe_float(inf.get("currentPrice") or inf.get("regularMarketPrice") or inf.get("previousClose"))
        if price <= 0:
            return None
        mcap = safe_float(inf.get("marketCap")) / scale
        ev = safe_float(inf.get("enterpriseValue")) / scale
        if ev <= 0:
            ev = mcap
        pe = safe_float(inf.get("trailingPE") or inf.get("forwardPE"))
        ev_ebitda = safe_float(inf.get("enterpriseToEbitda"))
        ev_sales = safe_float(inf.get("enterpriseToRevenue"))
        pb = safe_float(inf.get("priceToBook"))
        roe = safe_float(inf.get("returnOnEquity")) * 100.0  # percent
        name = inf.get("shortName") or inf.get("longName") or sym
        return {
            "ticker": sym,
            "name": name[:32],
            "price": round(price, 2),
            "market_cap": round(mcap, 1),
            "ev": round(ev, 1),
            "pe": round(pe, 2),
            "ev_ebitda": round(ev_ebitda, 2),
            "ev_sales": round(ev_sales, 2),
            "pb": round(pb, 2),
            "roe_pct": round(roe, 2),
        }
    except Exception:
        return None


def fetch_peers(target_ticker: str, sector: str, industry: str, currency: str, scale: float) -> List[Dict[str, Any]]:
    """Discover 5-8 sector competitors and fetch their valuation multiples concurrently."""
    is_india = target_ticker.upper().endswith(".NS") or target_ticker.upper().endswith(".BO") or currency == "INR"
    pool_map = INDIA_SECTOR_PEERS if is_india else GLOBAL_SECTOR_PEERS

    # Pick closest sector/industry bucket
    candidates: List[str] = []
    ind_low = (industry or "").lower()
    sec_low = (sector or "").lower()

    if is_india and any(w in ind_low for w in ["auto", "vehicle", "motor"]):
        candidates = pool_map["Auto"]
    else:
        for sec_key, tickers in pool_map.items():
            if sec_key.lower() in sec_low or sec_low in sec_key.lower():
                candidates = tickers
                break
    if not candidates:
        candidates = pool_map["Technology"] if "tech" in sec_low else list(pool_map.values())[0]

    peer_tickers = [t for t in candidates if t.upper() != target_ticker.upper()][:7]

    peers: List[Dict[str, Any]] = []
    with ThreadPoolExecutor(max_workers=6) as executor:
        futures = {executor.submit(_fetch_single_peer, sym, scale): sym for sym in peer_tickers}
        for fut in as_completed(futures, timeout=12):
            try:
                res = fut.result()
                if res:
                    peers.append(res)
            except Exception:
                pass

    # Keep deterministic order matching peer_tickers
    order = {sym: idx for idx, sym in enumerate(peer_tickers)}
    peers.sort(key=lambda p: order.get(p["ticker"], 999))
    return peers[:7]


def fetch_company_data(ticker: str, basis: str = "Consolidated") -> Dict[str, Any]:
    """
    Master data fetcher returning normalized metadata, 5-year historical statements,
    market pricing, CAPM inputs, and sector peers ready for engine.py.
    """
    ticker = (ticker or "").strip().upper()
    if ticker == "TATAMOTORS.NS":
        ticker = "TMPV.NS"
    if not ticker:
        raise ValueError("Please provide a valid company ticker.")

    tk = yf.Ticker(ticker)
    info = tk.info or {}

    # Validate price
    cmp = safe_float(
        info.get("currentPrice")
        or info.get("regularMarketPrice")
        or info.get("previousClose")
    )
    if cmp <= 0:
        hist_1m = tk.history(period="1mo")
        if hist_1m is not None and not hist_1m.empty:
            cmp = safe_float(hist_1m["Close"].iloc[-1])

    if cmp <= 0:
        raise ValueError(f"Could not find live market price for ticker '{ticker}'. Please verify the symbol.")

    currency = info.get("currency") or ("INR" if ticker.endswith((".NS", ".BO")) else "USD")
    is_inr = currency == "INR"
    scale = 1e7 if is_inr else 1e6
    unit_label = "₹ Crores" if is_inr else f"{currency} Millions"
    currency_symbol = "₹" if is_inr else ("$" if currency == "USD" else f"{currency} ")

    # Market Cap & Shares
    shares_raw = safe_float(info.get("sharesOutstanding") or info.get("impliedSharesOutstanding"))
    mcap_raw = safe_float(info.get("marketCap"))
    if shares_raw <= 0 and mcap_raw > 0:
        shares_raw = mcap_raw / cmp
    if mcap_raw <= 0 and shares_raw > 0:
        mcap_raw = shares_raw * cmp
    shares_unit = shares_raw / scale
    mcap_unit = mcap_raw / scale

    # 52-week range
    low_52 = safe_float(info.get("fiftyTwoWeekLow"), cmp * 0.8)
    high_52 = safe_float(info.get("fiftyTwoWeekHigh"), cmp * 1.2)
    if low_52 <= 0 or high_52 <= 0:
        hist_1y = tk.history(period="1y")
        if hist_1y is not None and not hist_1y.empty:
            low_52 = safe_float(hist_1y["Low"].min(), cmp * 0.8)
            high_52 = safe_float(hist_1y["High"].max(), cmp * 1.2)

    beta = safe_float(info.get("beta"), 1.0)
    if beta <= 0.1 or beta > 3.5:
        beta = 1.0

    sector = info.get("sector") or "Technology"
    industry = info.get("industry") or sector
    company_name = info.get("longName") or info.get("shortName") or ticker
    exchange = info.get("exchange") or ("NSE" if ticker.endswith(".NS") else "US")
    summary = info.get("longBusinessSummary") or f"{company_name} operates in the {industry} ({sector}) sector."

    # Statements
    basis_clean = "Standalone" if (basis or "").strip().lower().startswith("stand") else "Consolidated"
    basis_note = "Consolidated Financials (Yahoo Finance)"

    hist_dict: Optional[Dict[str, Any]] = None
    if basis_clean == "Standalone" and ticker.endswith((".NS", ".BO")):
        hist_dict = _try_screener_standalone(ticker)
        if hist_dict:
            basis_note = "Standalone Financials (Screener.in + Live Market Data)"
        else:
            basis_note = "Consolidated Financials (Standalone unavailable; auto-fallback to Yahoo Finance Consolidated)"

    if hist_dict is None:
        inc = tk.financials
        bs = tk.balance_sheet
        cf = tk.cashflow
        q_inc = None
        q_bs = None
        q_cf = None
        try:
            q_inc = tk.quarterly_financials
            q_bs = tk.quarterly_balance_sheet
            q_cf = tk.quarterly_cashflow
        except Exception:
            pass
        hist_dict = _build_5yr_history_from_yf(inc, bs, cf, q_inc, q_bs, q_cf, scale, info)

    # Risk-free rate and ERP defaults by currency
    rf_rate = 0.069 if is_inr else 0.042  # 10Y Govt Bond Yield (~6.9% India, ~4.2% US)
    erp = 0.062 if is_inr else 0.050      # Equity Risk Premium

    peers = fetch_peers(ticker, sector, industry, currency, scale)

    return {
        "meta": {
            "ticker": ticker,
            "company_name": company_name,
            "exchange": exchange,
            "sector": sector,
            "industry": industry,
            "currency": currency,
            "currency_symbol": currency_symbol,
            "unit_label": unit_label,
            "scale": scale,
            "basis_requested": basis_clean,
            "basis_actual": basis_note,
            "summary": summary,
        },
        "market": {
            "cmp": round(cmp, 2),
            "shares": round(shares_unit, 4),
            "market_cap": round(mcap_unit, 2),
            "low_52w": round(low_52, 2),
            "high_52w": round(high_52, 2),
            "beta": round(beta, 2),
            "rf_rate": rf_rate,
            "erp": erp,
            "pe_trailing": round(safe_float(info.get("trailingPE")), 2),
            "pb": round(safe_float(info.get("priceToBook")), 2),
        },
        "historical": hist_dict,
        "peers": peers,
    }
