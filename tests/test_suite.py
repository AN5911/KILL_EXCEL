"""
tests/test_suite.py
-------------------
Comprehensive automated verification of engine math, edge cases (zero-debt & loss-making),
11-tab Excel formula integrity, 4-page PDF report generation, and FastAPI endpoints.
"""

from __future__ import annotations

import io
import math
import sys
from pathlib import Path
from unittest.mock import patch

import openpyxl
import pytest
from fastapi.testclient import TestClient
from PyPDF2 import PdfReader

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from engine import run_valuation_model
from excel_generator import generate_excel_workbook
from main import app
from pdf_generator import generate_pdf_report


def _sample_raw_data(zero_debt: bool = False, loss_making: bool = False) -> dict:
    rev = [10000.0, 11500.0, 13200.0, 15000.0, 17200.0]
    cogs = [5500.0, 6200.0, 7100.0, 8000.0, 9100.0]
    gp = [r - c for r, c in zip(rev, cogs)]
    if loss_making:
        ebitda = [-400.0, -300.0, -250.0, -150.0, -100.0]
        da = [300.0, 320.0, 340.0, 360.0, 380.0]
        ebit = [e - d for e, d in zip(ebitda, da)]
        interest = [0.0] * 5 if zero_debt else [120.0] * 5
        ebt = [eb - i for eb, i in zip(ebit, interest)]
        tax = [0.0] * 5
        ni = list(ebt)
        cfo = [-200.0, -150.0, -100.0, -50.0, -20.0]
    else:
        ebitda = [2200.0, 2600.0, 3100.0, 3600.0, 4200.0]
        da = [400.0, 440.0, 480.0, 520.0, 560.0]
        ebit = [e - d for e, d in zip(ebitda, da)]
        interest = [0.0] * 5 if zero_debt else [180.0, 170.0, 160.0, 150.0, 140.0]
        ebt = [eb - i for eb, i in zip(ebit, interest)]
        tax = [round(e * 0.25, 2) for e in ebt]
        ni = [round(e - t, 2) for e, t in zip(ebt, tax)]
        cfo = [1800.0, 2100.0, 2600.0, 3000.0, 3550.0]

    sga = [max(0.0, g - eb) for g, eb in zip(gp, ebitda)]
    capex = [600.0, 650.0, 720.0, 800.0, 900.0]
    fcf = [c - cx for c, cx in zip(cfo, capex)]

    cash = [1500.0, 1900.0, 2400.0, 3100.0, 3900.0]
    rec = [1600.0, 1800.0, 2100.0, 2400.0, 2750.0]
    inv = [800.0, 900.0, 1000.0, 1100.0, 1250.0]
    other_ca = [400.0] * 5
    ca = [c + r + i + o for c, r, i, o in zip(cash, rec, inv, other_ca)]
    ppe = [3000.0, 3210.0, 3450.0, 3730.0, 4070.0]
    other_nca = [1200.0] * 5
    ta = [c + p + o for c, p, o in zip(ca, ppe, other_nca)]

    pay = [900.0, 1020.0, 1150.0, 1300.0, 1480.0]
    st_debt = [0.0] * 5 if zero_debt else [400.0, 380.0, 360.0, 340.0, 320.0]
    other_cl = [500.0] * 5
    cl = [p + s + o for p, s, o in zip(pay, st_debt, other_cl)]
    lt_debt = [0.0] * 5 if zero_debt else [1400.0, 1300.0, 1200.0, 1100.0, 1000.0]
    other_ncl = [300.0] * 5
    td = [s + l for s, l in zip(st_debt, lt_debt)]
    tl = [c + l + o for c, l, o in zip(cl, lt_debt, other_ncl)]
    eq = [a - l for a, l in zip(ta, tl)]

    return {
        "meta": {
            "ticker": "TESTCO.NS",
            "company_name": "TestCo Technologies Ltd",
            "exchange": "NSE",
            "sector": "Technology",
            "industry": "IT Services",
            "currency": "INR",
            "currency_symbol": "₹",
            "unit_label": "₹ Crores",
            "scale": 1e7,
            "basis_requested": "Consolidated",
            "basis_actual": "Consolidated Financials (Test Fixture)",
            "summary": "TestCo Technologies provides enterprise software and digital engineering globally.",
        },
        "market": {
            "cmp": 1450.0,
            "shares": 35.0,
            "market_cap": 50750.0,
            "low_52w": 1120.0,
            "high_52w": 1680.0,
            "beta": 0.95,
            "rf_rate": 0.069,
            "erp": 0.062,
            "pe_trailing": 21.5,
            "pb": 5.2,
        },
        "historical": {
            "years": ["FY21", "FY22", "FY23", "FY24", "FY25"],
            "revenue": rev, "cogs": cogs, "gross_profit": gp, "sga_other": sga,
            "ebitda": ebitda, "da": da, "ebit": ebit, "interest": interest,
            "ebt": ebt, "tax": tax, "net_income": ni,
            "cash": cash, "receivables": rec, "inventory": inv, "other_ca": other_ca,
            "current_assets": ca, "net_ppe": ppe, "other_nca": other_nca, "total_assets": ta,
            "payables": pay, "st_debt": st_debt, "other_cl": other_cl,
            "current_liabilities": cl, "lt_debt": lt_debt, "other_ncl": other_ncl,
            "total_debt": td, "total_liabilities": tl, "total_equity": eq,
            "minority_interest": [0.0] * 5,
            "cfo": cfo, "capex": capex, "cfi": [-cx for cx in capex],
            "cff": [-400.0] * 5, "dividends": [400.0] * 5, "fcf": fcf,
        },
        "peers": [
            {"ticker": "PEER1.NS", "name": "Peer One Ltd", "price": 2100.0, "market_cap": 80000.0, "ev": 78000.0, "pe": 24.0, "ev_ebitda": 16.5, "ev_sales": 4.1, "pb": 6.2, "roe_pct": 25.0},
            {"ticker": "PEER2.NS", "name": "Peer Two Ltd", "price": 1600.0, "market_cap": 45000.0, "ev": 44000.0, "pe": 22.0, "ev_ebitda": 15.0, "ev_sales": 3.5, "pb": 5.0, "roe_pct": 21.0},
            {"ticker": "PEER3.NS", "name": "Peer Three Ltd", "price": 980.0, "market_cap": 30000.0, "ev": 31000.0, "pe": 19.5, "ev_ebitda": 13.5, "ev_sales": 2.9, "pb": 4.2, "roe_pct": 18.0},
            {"ticker": "PEER4.NS", "name": "Peer Four Ltd", "price": 3200.0, "market_cap": 95000.0, "ev": 92000.0, "pe": 27.0, "ev_ebitda": 18.0, "ev_sales": 4.8, "pb": 7.1, "roe_pct": 28.0},
            {"ticker": "PEER5.NS", "name": "Peer Five Ltd", "price": 1200.0, "market_cap": 25000.0, "ev": 25500.0, "pe": 20.5, "ev_ebitda": 14.0, "ev_sales": 3.1, "pb": 4.5, "roe_pct": 19.5},
        ],
    }


def _assert_no_nans(obj):
    if isinstance(obj, dict):
        for v in obj.values():
            _assert_no_nans(v)
    elif isinstance(obj, list):
        for v in obj:
            _assert_no_nans(v)
    elif isinstance(obj, float):
        assert not math.isnan(obj) and not math.isinf(obj), f"Found invalid float: {obj}"


@pytest.mark.parametrize("fy", [5, 10])
@pytest.mark.parametrize("zero_debt,loss_making", [(False, False), (True, False), (True, True)])
def test_engine_balance_sheet_and_safety(fy: int, zero_debt: bool, loss_making: bool):
    raw = _sample_raw_data(zero_debt=zero_debt, loss_making=loss_making)
    model = run_valuation_model(raw, forecast_years=fy)
    _assert_no_nans(model)

    assert model["forecast_years"] == fy
    for scen_name in ("Base", "Bull", "Bear"):
        bs_checks = model["scenarios"][scen_name]["statements"]["bs_check"]
        assert len(bs_checks) == fy
        for diff in bs_checks:
            assert abs(diff) < 1e-3, f"Balance sheet failed to balance in {scen_name}: {diff}"

    assert 0 <= model["summary"]["health_score"] <= 8
    assert model["summary"]["verdict"] in ("UNDERVALUED", "FAIRLY VALUED", "OVERVALUED")


def test_excel_11_tabs_and_live_formulas():
    raw = _sample_raw_data(zero_debt=False, loss_making=False)
    model = run_valuation_model(raw, forecast_years=5)
    xlsx_bytes = generate_excel_workbook(model)
    assert len(xlsx_bytes) > 25000

    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
    expected_tabs = [
        "1_Executive_Summary",
        "2_Editable_Assumptions",
        "3_Past_5Yr_Financials",
        "4_Ratios_&_DuPont",
        "5_Schedules_WC_CapEx_Debt",
        "6_Future_3_Statements",
        "7_WACC_&_CAPM",
        "8_DCF_Fair_Value",
        "9_Peer_Comps",
        "10_What_If_Sensitivity",
        "11_Health_&_Cash_Audit",
    ]
    assert wb.sheetnames == expected_tabs

    # Verify every tab has gridlines off, freeze panes, and 2-line guide box, and zero formula error tokens
    error_tokens = ("#DIV/0!", "#REF!", "#NAME?", "#VALUE!", "#N/A", "NaN")
    for name in expected_tabs:
        ws = wb[name]
        assert ws.views.sheetView[0].showGridLines is False
        assert ws.freeze_panes is not None
        assert "HOW TO READ THIS SHEET" in str(ws["A3"].value)
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str):
                    for err in error_tokens:
                        assert err not in val, f"Error token {err} found in {name}: {val}"

    # Verify Base/Bull/Bear dropdown + Football Field native chart on Tab 1
    ws1 = wb["1_Executive_Summary"]
    assert ws1["C7"].value == "Base"
    assert ws1["C7"].comment is not None
    assert len(ws1.data_validations.dataValidation) >= 1
    assert len(ws1._charts) == 1
    assert "PLAYBOOK" in str(ws1["A48"].value)

    # Verify Tab 6 Balance Sheet Check Row 38 uses live formula + hover guide
    ws6 = wb["6_Future_3_Statements"]
    assert str(ws6["C38"].value).startswith("=IFERROR(")
    assert ws6["A38"].comment is not None

    # Verify Tab 10 sensitivity matrices use live Excel formulas
    ws10 = wb["10_What_If_Sensitivity"]
    assert str(ws10["B8"].value).startswith("=IFERROR(")
    assert str(ws10["D10"].value).startswith("=IFERROR(")


def test_pdf_4_pages_generation():
    raw = _sample_raw_data(zero_debt=False, loss_making=False)
    model = run_valuation_model(raw, forecast_years=5)
    pdf_bytes = generate_pdf_report(model)
    assert len(pdf_bytes) > 20000

    reader = PdfReader(io.BytesIO(pdf_bytes))
    assert len(reader.pages) == 4
    p1_text = reader.pages[0].extract_text()
    assert "TESTCO TECHNOLOGIES" in p1_text.upper()
    p4_text = reader.pages[3].extract_text()
    assert "REVERSE DCF" in p4_text.upper()


def test_fastapi_endpoints():
    client = TestClient(app)

    r_home = client.get("/")
    assert r_home.status_code == 200
    assert "KillExcel" in r_home.text

    r_health = client.get("/api/health")
    assert r_health.status_code == 200
    assert r_health.json()["status"] == "ok"

    r_search = client.get("/api/search?q=TCS")
    assert r_search.status_code == 200
    items = r_search.json()
    assert any(x["symbol"] == "TCS.NS" for x in items)

    sample = _sample_raw_data()
    with patch("main.fetch_company_data", return_value=sample):
        r_ana = client.get("/api/analyze?ticker=TESTCO.NS&forecast_years=10&basis=Consolidated")
        assert r_ana.status_code == 200
        data = r_ana.json()
        assert data["forecast_years"] == 10
        assert data["summary"]["health_score"] >= 6

        r_xl = client.get("/api/download/excel?ticker=TESTCO.NS&forecast_years=10&basis=Consolidated")
        assert r_xl.status_code == 200
        assert "spreadsheetml" in r_xl.headers["content-type"]

        r_pdf = client.get("/api/download/pdf?ticker=TESTCO.NS&forecast_years=10&basis=Consolidated")
        assert r_pdf.status_code == 200
        assert "application/pdf" in r_pdf.headers["content-type"]
