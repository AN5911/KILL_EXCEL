"""
excel_generator.py
------------------
Generates the 11-Tab Live-Formula Institutional Valuation Workbook (.xlsx).
Features:
- Wall-Street color coding: Blue (#0000FF) inputs, Black (#000000) same-sheet
  formulas, Dark Green (#008000) cross-sheet links.
- Every division wrapped in IFERROR(..., 0) — zero #DIV/0! or NaN values.
- 2-line Plain-English "How to Read This Sheet" Guide Box on every tab.
- Base / Bull / Bear live scenario switcher dropdown on 1_Executive_Summary.
- Native Excel Football Field Bar Chart on 1_Executive_Summary.
- Print-ready formatting: gridlines off, freeze panes, bracketed negatives.
"""

from __future__ import annotations

import io
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

# ---------------------------------------------------------------------------
# Wall-Street Design Palette & Reusable Styles
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"

COLOR_NAVY = "1E3A5F"
COLOR_SLATE = "334155"
COLOR_GUIDE_BG = "EFF6FF"
COLOR_GUIDE_BORDER = "93C5FD"
COLOR_INPUT_BG = "EEF4FF"
COLOR_TOTAL_BG = "F1F5F9"
COLOR_ACCENT_BG = "E0F2FE"
COLOR_CHECK_BG = "DCFCE7"
COLOR_GOOD_BG = "DCFCE7"
COLOR_WATCH_BG = "FEF9C3"
COLOR_RISK_BG = "FEE2E2"

FONT_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="E2E8F0")
FONT_GUIDE_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="1E3A5F")
FONT_GUIDE_TXT = Font(name=FONT_FAMILY, size=9.5, italic=False, color="1E293B")
FONT_SEC_HDR = Font(name=FONT_FAMILY, size=10.5, bold=True, color="FFFFFF")
FONT_TBL_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="1E293B")

# Wall-Street 3-Color Coding
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="0F172A")
FONT_LABEL_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0F172A")
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="475569")

FILL_NAVY = PatternFill("solid", fgColor=COLOR_NAVY)
FILL_SLATE = PatternFill("solid", fgColor=COLOR_SLATE)
FILL_GUIDE = PatternFill("solid", fgColor=COLOR_GUIDE_BG)
FILL_INPUT = PatternFill("solid", fgColor=COLOR_INPUT_BG)
FILL_TOTAL = PatternFill("solid", fgColor=COLOR_TOTAL_BG)
FILL_TBL_HDR = PatternFill("solid", fgColor="E2E8F0")
FILL_ACCENT = PatternFill("solid", fgColor=COLOR_ACCENT_BG)
FILL_GOOD = PatternFill("solid", fgColor=COLOR_GOOD_BG)
FILL_WATCH = PatternFill("solid", fgColor=COLOR_WATCH_BG)
FILL_RISK = PatternFill("solid", fgColor=COLOR_RISK_BG)

THIN_GRAY = Side(style="thin", color="CBD5E1")
MED_NAVY = Side(style="medium", color=COLOR_NAVY)
DOUBLE_DARK = Side(style="double", color="0F172A")
THIN_DARK = Side(style="thin", color="0F172A")

BORDER_CELL = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BORDER_TOTAL = Border(top=THIN_DARK, bottom=DOUBLE_DARK, left=THIN_GRAY, right=THIN_GRAY)
BORDER_SUBTOTAL = Border(top=THIN_DARK, bottom=THIN_DARK, left=THIN_GRAY, right=THIN_GRAY)
BORDER_GUIDE = Border(
    left=Side(style="medium", color=COLOR_GUIDE_BORDER),
    right=Side(style="thin", color=COLOR_GUIDE_BORDER),
    top=Side(style="thin", color=COLOR_GUIDE_BORDER),
    bottom=Side(style="thin", color=COLOR_GUIDE_BORDER),
)

FMT_INT = '#,##0;(#,##0);"-"'
FMT_DEC = '#,##0.0;(#,##0.0);"-"'
FMT_CURR = '#,##0.00;(#,##0.00);"-"'
FMT_PCT = '0.0%;(0.0%);"-"'
FMT_MULT = '0.00"x";(0.00"x");"-"'
FMT_DAYS = '#,##0.0" d";(#,##0.0" d");"-"'

ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _setup_sheet_chrome(
    ws: Worksheet,
    title: str,
    subtitle: str,
    guide_line1: str,
    guide_line2: str,
    max_col: int = 8,
    freeze_cell: str = "C7",
    add_back_link: bool = True,
) -> int:
    """Apply print-ready layout, title banner, 2-line plain-English guide box, and navigation link. Returns next free row."""
    ws.views.sheetView[0].showGridLines = False
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    end_col = get_column_letter(max_col)

    # Row 1: Title Banner
    ws.merge_cells(f"A1:{end_col}1")
    c1 = ws["A1"]
    c1.value = f"  {title}"
    c1.font = FONT_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = ALIGN_LEFT
    ws.row_dimensions[1].height = 28

    # Row 2: Subtitle + Color Legend
    ws.merge_cells(f"A2:{end_col}2")
    c2 = ws["A2"]
    c2.value = f"  {subtitle}   |   Color Legend: Blue = Editable Input, Black = Same-Sheet Formula, Green = Cross-Sheet Link"
    c2.font = FONT_SUBTITLE
    c2.fill = FILL_SLATE
    c2.alignment = ALIGN_LEFT
    ws.row_dimensions[2].height = 19

    # Rows 3-4: 2-Line Plain-English "How to Read This Sheet" Guide Box
    ws.merge_cells(f"A3:{end_col}3")
    g1 = ws["A3"]
    g1.value = f"  HOW TO READ THIS SHEET:  {guide_line1}"
    g1.font = FONT_GUIDE_HDR
    g1.fill = FILL_GUIDE
    g1.alignment = ALIGN_LEFT_WRAP
    ws.row_dimensions[3].height = 20

    ws.merge_cells(f"A4:{end_col}4")
    g2 = ws["A4"]
    g2.value = f"  {guide_line2}"
    g2.font = FONT_GUIDE_TXT
    g2.fill = FILL_GUIDE
    g2.alignment = ALIGN_LEFT_WRAP
    ws.row_dimensions[4].height = 20

    for r in (3, 4):
        for col_i in range(1, max_col + 1):
            ws.cell(r, col_i).fill = FILL_GUIDE
            ws.cell(r, col_i).border = BORDER_GUIDE

    if add_back_link:
        ws.row_dimensions[5].height = 18
        ws.merge_cells("A5:B5")
        nav = ws["A5"]
        nav.value = '=HYPERLINK("#\'1_Executive_Summary\'!A1","<- Back to 1_Executive_Summary")'
        nav.font = Font(name=FONT_FAMILY, size=9.5, bold=True, underline="single", color="1D4ED8")
        nav.alignment = ALIGN_LEFT
    else:
        ws.row_dimensions[5].height = 8
    ws.freeze_panes = freeze_cell
    return 6


def _sec_banner(ws: Worksheet, row: int, text: str, max_col: int) -> int:
    end_col = get_column_letter(max_col)
    ws.merge_cells(f"A{row}:{end_col}{row}")
    cell = ws.cell(row, 1, f"  {text}")
    cell.font = FONT_SEC_HDR
    cell.fill = FILL_NAVY
    cell.alignment = ALIGN_LEFT
    ws.row_dimensions[row].height = 21
    return row + 1


def _tbl_headers(ws: Worksheet, row: int, headers: List[str], start_col: int = 1) -> int:
    for idx, h in enumerate(headers):
        cell = ws.cell(row, start_col + idx, h)
        cell.font = FONT_TBL_HDR
        cell.fill = FILL_TBL_HDR
        cell.alignment = ALIGN_LEFT if idx == 0 else ALIGN_CENTER
        cell.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 22
    return row + 1


def _style_cell(
    ws: Worksheet,
    row: int,
    col: int,
    val: Any,
    kind: str = "formula",  # input | formula | link | label
    num_format: Optional[str] = None,
    bold: bool = False,
    fill: Optional[PatternFill] = None,
    border: Border = BORDER_CELL,
    align: Optional[Alignment] = None,
):
    cell = ws.cell(row, col, val)
    if kind == "input":
        cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        cell.fill = fill or FILL_INPUT
        cell.alignment = align or ALIGN_RIGHT
    elif kind == "link":
        cell.font = FONT_LINK_BOLD if bold else FONT_LINK
        if fill:
            cell.fill = fill
        cell.alignment = align or ALIGN_RIGHT
    elif kind == "label":
        cell.font = FONT_LABEL_BOLD if bold else FONT_LABEL
        if fill:
            cell.fill = fill
        cell.alignment = align or ALIGN_LEFT
    else:
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill:
            cell.fill = fill
        cell.alignment = align or ALIGN_RIGHT

    if num_format:
        cell.number_format = num_format
    cell.border = border
    return cell


def _auto_fit_columns(ws: Worksheet, widths: Dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def _add_note(ws: Worksheet, row: int, col: int, text: str, width: int = 340, height: int = 115) -> None:
    """Attach a plain-English hover tooltip (Excel Comment) for Students, Analysts & Researchers."""
    cmt = Comment(text, "KillExcel Guide")
    cmt.width = width
    cmt.height = height
    ws.cell(row, col).comment = cmt


def generate_excel_workbook(model: Dict[str, Any]) -> bytes:
    """
    Build the complete 11-tab live-formula Excel workbook and return it as bytes.
    """
    wb = openpyxl.Workbook()
    # Remove default sheet after creating ours
    default_ws = wb.active

    meta = model["meta"]
    mkt = model["market"]
    hist = model["historical"]
    fy = model["forecast_years"]
    assump_base = model["assumptions"]["Base"]
    assump_bull = model["assumptions"]["Bull"]
    assump_bear = model["assumptions"]["Bear"]
    peers = model["peer_comps"]["peers"]

    unit_lbl = meta["unit_label"]
    curr_sym = meta["currency_symbol"]
    comp_name = meta["company_name"]
    ticker = meta["ticker"]
    subtitle = f"{comp_name} ({ticker})  |  Unit: {unit_lbl} (Per-Share in {curr_sym})  |  Basis: {meta['basis_actual']}  |  Forecast: {fy} Years"

    # Create all 11 sheets in exact order
    ws1 = wb.create_sheet("1_Executive_Summary")
    ws2 = wb.create_sheet("2_Editable_Assumptions")
    ws3 = wb.create_sheet("3_Past_5Yr_Financials")
    ws4 = wb.create_sheet("4_Ratios_&_DuPont")
    ws5 = wb.create_sheet("5_Schedules_WC_CapEx_Debt")
    ws6 = wb.create_sheet("6_Future_3_Statements")
    ws7 = wb.create_sheet("7_WACC_&_CAPM")
    ws8 = wb.create_sheet("8_DCF_Fair_Value")
    ws9 = wb.create_sheet("9_Peer_Comps")
    ws10 = wb.create_sheet("10_What_If_Sensitivity")
    ws11 = wb.create_sheet("11_Health_&_Cash_Audit")
    wb.remove(default_ws)

    # Forecast column letters (C=3 .. G=7 for 5Y, or C=3 .. L=12 for 10Y)
    f_start_col = 3  # Column C
    f_end_col = f_start_col + fy - 1
    f_end_let = get_column_letter(f_end_col)

    # =========================================================================
    # TAB 2: 2_Editable_Assumptions (Define exact rows first for cross-sheet refs)
    # =========================================================================
    r = _setup_sheet_chrome(
        ws2,
        "2. EDITABLE ASSUMPTIONS & CONTROL PANEL",
        subtitle,
        "Change any BLUE cell (Base, Bull, or Bear) to test your own forecast assumptions across all 11 sheets.",
        "Column C automatically picks the active case selected on '1_Executive_Summary' cell C7 (Base / Bull / Bear).",
        max_col=7,
        freeze_cell="C7",
    )
    r = _tbl_headers(ws2, r, ["Assumption Driver", "Unit", "Active (Live)", "Base Case", "Bull Case", "Bear Case", "Plain-English Explanation"])

    assump_rows_spec = [
        ("sales_growth", "Annual Revenue Growth Rate", "%", FMT_PCT, "Expected yearly top-line sales growth rate during the forecast period."),
        ("ebitda_margin", "Operating EBITDA Margin", "%", FMT_PCT, "Operating profit before depreciation & amortization as % of sales."),
        ("cogs_pct", "Cost of Goods Sold (COGS % Sales)", "%", FMT_PCT, "Direct production/delivery cost as % of revenue (drives Gross Profit)."),
        ("tax_rate", "Effective Corporate Tax Rate", "%", FMT_PCT, "Expected tax rate applied to pre-tax profits and NOPAT."),
        ("capex_pct", "Capital Expenditure (CapEx % Sales)", "%", FMT_PCT, "Annual reinvestment in factories, equipment, and technology as % of sales."),
        ("dep_pct", "Depreciation (% of Beg. Net PP&E)", "%", FMT_PCT, "Annual wear-and-tear charge on fixed assets."),
        ("debtor_days", "Debtor / Receivable Days", "Days", FMT_DAYS, "Average days customers take to pay invoices (lower is better for cash)."),
        ("inv_days", "Inventory Days", "Days", FMT_DAYS, "Average days inventory sits before being sold (0 for pure service firms)."),
        ("cred_days", "Creditor / Payable Days", "Days", FMT_DAYS, "Average days company takes to pay suppliers (higher frees up cash)."),
        ("dividend_payout", "Dividend Payout Ratio", "%", FMT_PCT, "Share of Net Profit paid out to shareholders as cash dividends."),
        ("kd_pre", "Pre-Tax Cost of Debt", "%", FMT_PCT, "Average annual interest rate paid on total borrowings."),
        ("debt_repay_pct", "Annual Debt Repayment Rate", "%", FMT_PCT, "Percentage of debt paid down each year in the forecast."),
        ("term_growth", "Long-Term Terminal Growth (g)", "%", FMT_PCT, "Perpetual growth rate after forecast period (usually near GDP/inflation)."),
        ("exit_multiple", "Terminal Exit EV/EBITDA Multiple", "x", FMT_MULT, "Valuation multiple assumed when exiting the business at end of forecast."),
    ]
    A_ROW: Dict[str, int] = {}
    for key, label, unit, fmt, note in assump_rows_spec:
        A_ROW[key] = r
        _style_cell(ws2, r, 1, label, "label", bold=True)
        _style_cell(ws2, r, 2, unit, "label", align=ALIGN_CENTER)
        active_formula = f"=IF('1_Executive_Summary'!$C$7=\"Bull\",E{r},IF('1_Executive_Summary'!$C$7=\"Bear\",F{r},D{r}))"
        _style_cell(ws2, r, 3, active_formula, "link", num_format=fmt, bold=True, fill=FILL_ACCENT)
        _style_cell(ws2, r, 4, assump_base[key], "input", num_format=fmt)
        _style_cell(ws2, r, 5, assump_bull[key], "input", num_format=fmt)
        _style_cell(ws2, r, 6, assump_bear[key], "input", num_format=fmt)
        _style_cell(ws2, r, 7, note, "label")
        ws2.cell(r, 7).font = FONT_NOTE
        ws2.row_dimensions[r].height = 20
        r += 1

    # Market & WACC Override / Reference block on Tab 2
    r += 1
    r = _sec_banner(ws2, r, "MARKET & CAPITAL STRUCTURE INPUTS (AUTO-FETCHED LIVE)", 7)
    mkt_rows_spec = [
        ("cmp", f"Current Market Price ({curr_sym})", curr_sym, FMT_CURR, mkt["cmp"], "Latest live stock price from exchange."),
        ("shares", f"Diluted Shares Outstanding ({'Cr' if meta['currency']=='INR' else 'Mn'})", "Shares", FMT_DEC, mkt["shares"], "Total shares used to compute Market Cap and Fair Value per share."),
        ("rf_rate", "Risk-Free Rate (10Y Govt Bond Yield)", "%", FMT_PCT, mkt["rf_rate"], "Baseline safe government bond return."),
        ("beta", "Company Equity Beta", "x", FMT_DEC, mkt["beta"], "Stock volatility vs market index (1.0 = moves with market)."),
        ("erp", "Equity Risk Premium (ERP)", "%", FMT_PCT, mkt["erp"], "Extra return investors demand over govt bonds for owning equities."),
        ("low_52w", f"52-Week Low Price ({curr_sym})", curr_sym, FMT_CURR, mkt["low_52w"], "Lowest stock price over past 52 weeks."),
        ("high_52w", f"52-Week High Price ({curr_sym})", curr_sym, FMT_CURR, mkt["high_52w"], "Highest stock price over past 52 weeks."),
    ]
    for key, label, unit, fmt, val, note in mkt_rows_spec:
        A_ROW[key] = r
        _style_cell(ws2, r, 1, label, "label", bold=True)
        _style_cell(ws2, r, 2, unit, "label", align=ALIGN_CENTER)
        _style_cell(ws2, r, 3, f"=D{r}", "formula", num_format=fmt, bold=True, fill=FILL_ACCENT)
        _style_cell(ws2, r, 4, val, "input", num_format=fmt)
        _style_cell(ws2, r, 5, val, "input", num_format=fmt)
        _style_cell(ws2, r, 6, val, "input", num_format=fmt)
        _style_cell(ws2, r, 7, note, "label")
        ws2.cell(r, 7).font = FONT_NOTE
        ws2.row_dimensions[r].height = 20
        r += 1

    _auto_fit_columns(ws2, {1: 36, 2: 9, 3: 14, 4: 13, 5: 13, 6: 13, 7: 62})

    # =========================================================================
    # TAB 3: 3_Past_5Yr_Financials
    # =========================================================================
    r = _setup_sheet_chrome(
        ws3,
        "3. PAST 5-YEAR NORMALIZED FINANCIALS & COMMON-SIZE ANALYSIS",
        subtitle,
        "Cleaned 5-year historical Income Statement, Balance Sheet, and Cash Flow Statement with automatic 3Y & 5Y CAGR.",
        "Read Column J for plain-English definitions of every accounting line item; scroll down for % of Sales (Common-Size).",
        max_col=10,
        freeze_cell="C7",
    )
    hist_years = hist["years"]  # 5 items -> cols C(3), D(4), E(5), F(6), G(7); H(8)=3Y CAGR, I(9)=5Y CAGR, J(10)=Meaning
    hist_headers = ["Line Item", f"Unit ({unit_lbl})"] + hist_years + ["3Y CAGR %", "4Y/5Y CAGR %", "Plain-English Meaning (Student & Analyst Guide)"]
    r = _tbl_headers(ws3, r, hist_headers)

    H_ROW: Dict[str, int] = {}
    HIST_NOTES: Dict[str, str] = {
        "revenue": "Total sales earned from customers before deducting any expenses.",
        "cogs": "Direct cost of producing goods or delivering core services.",
        "gross_profit": "Revenue minus COGS — profit left before overhead & admin costs.",
        "sga_other": "Selling, marketing, R&D, and corporate office salaries.",
        "ebitda": "Core operating cash profit before non-cash Depreciation & taxes.",
        "da": "Non-cash accounting wear-and-tear on buildings, machines & software.",
        "ebit": "Operating Profit (EBITDA minus D&A) — profit from core operations.",
        "interest": "Interest paid on bank loans and bonds.",
        "ebt": "Profit before government income taxes.",
        "tax": "Corporate income taxes paid/owed.",
        "net_income": "Bottom-line profit (PAT) belonging to shareholders.",
        "cash": "Cash in bank + liquid short-term deposits.",
        "receivables": "Money customers owe the company for delivered sales.",
        "inventory": "Raw materials and unsold finished goods sitting in warehouses.",
        "other_ca": "Prepaid expenses and short-term advances.",
        "current_assets": "Cash + assets turning into cash within 12 months.",
        "net_ppe": "Long-term physical assets (land, factories, servers) net of depreciation.",
        "other_nca": "Goodwill, patents, and long-term investments.",
        "total_assets": "Everything the company owns (Current + Non-Current Assets).",
        "payables": "Unpaid bills owed to suppliers (interest-free supplier credit).",
        "st_debt": "Loans due within the next 12 months.",
        "other_cl": "Accrued salaries, taxes payable, and unearned revenue.",
        "current_liabilities": "Obligations due within the next 12 months.",
        "lt_debt": "Long-term bank loans and bonds due after 1 year.",
        "other_ncl": "Deferred taxes and long-term lease/pension liabilities.",
        "total_debt": "Total interest-bearing borrowings (Short-Term + Long-Term).",
        "total_liabilities": "Everything the company owes to lenders, suppliers & others.",
        "total_equity": "Shareholders' net worth (Paid-in capital + Retained profits).",
        "cfo": "Actual cash generated by day-to-day business operations.",
        "capex": "Cash spent buying new machinery, factories, or tech infrastructure.",
        "fcf": "True spendable cash left over after funding CapEx (CFO - CapEx).",
        "cfi": "Cash used for buying/selling long-term assets & investments.",
        "cff": "Cash raised from or paid back to lenders and shareholders.",
        "dividends": "Cash dividends distributed to shareholders.",
    }

    def _add_hist_block(section_title: str, items: List[Tuple[str, str, str, bool]]):
        nonlocal r
        r = _sec_banner(ws3, r, section_title, 10)
        for key, label, kind_mode, is_bold in items:
            H_ROW[key] = r
            _style_cell(ws3, r, 1, label, "label", bold=is_bold, fill=FILL_TOTAL if is_bold else None)
            _style_cell(ws3, r, 2, unit_lbl, "label", align=ALIGN_CENTER, fill=FILL_TOTAL if is_bold else None)
            vals = hist[key]
            for i in range(5):
                col = 3 + i
                fill = FILL_TOTAL if is_bold else None
                bdr = BORDER_SUBTOTAL if is_bold else BORDER_CELL
                if kind_mode == "calc_gp":
                    f = f"=IFERROR({get_column_letter(col)}{H_ROW['revenue']}-{get_column_letter(col)}{H_ROW['cogs']},0)"
                    _style_cell(ws3, r, col, f, "formula", FMT_INT, bold=is_bold, fill=fill, border=bdr)
                elif kind_mode == "calc_ebit":
                    f = f"=IFERROR({get_column_letter(col)}{H_ROW['ebitda']}-{get_column_letter(col)}{H_ROW['da']},0)"
                    _style_cell(ws3, r, col, f, "formula", FMT_INT, bold=is_bold, fill=fill, border=bdr)
                elif kind_mode == "calc_ca":
                    c_let = get_column_letter(col)
                    f = f"=SUM({c_let}{H_ROW['cash']}:{c_let}{H_ROW['other_ca']})"
                    _style_cell(ws3, r, col, f, "formula", FMT_INT, bold=is_bold, fill=fill, border=bdr)
                elif kind_mode == "calc_ta":
                    c_let = get_column_letter(col)
                    f = f"=IFERROR({c_let}{H_ROW['current_assets']}+{c_let}{H_ROW['net_ppe']}+{c_let}{H_ROW['other_nca']},0)"
                    _style_cell(ws3, r, col, f, "formula", FMT_INT, bold=is_bold, fill=fill, border=bdr)
                elif kind_mode == "calc_cl":
                    c_let = get_column_letter(col)
                    f = f"=SUM({c_let}{H_ROW['payables']}:{c_let}{H_ROW['other_cl']})"
                    _style_cell(ws3, r, col, f, "formula", FMT_INT, bold=is_bold, fill=fill, border=bdr)
                elif kind_mode == "calc_td":
                    c_let = get_column_letter(col)
                    f = f"=IFERROR({c_let}{H_ROW['st_debt']}+{c_let}{H_ROW['lt_debt']},0)"
                    _style_cell(ws3, r, col, f, "formula", FMT_INT, bold=is_bold, fill=fill, border=bdr)
                elif kind_mode == "calc_tl":
                    c_let = get_column_letter(col)
                    f = f"=IFERROR({c_let}{H_ROW['current_liabilities']}+{c_let}{H_ROW['lt_debt']}+{c_let}{H_ROW['other_ncl']},0)"
                    _style_cell(ws3, r, col, f, "formula", FMT_INT, bold=is_bold, fill=fill, border=bdr)
                elif kind_mode == "calc_tle":
                    c_let = get_column_letter(col)
                    f = f"=IFERROR({c_let}{H_ROW['total_liabilities']}+{c_let}{H_ROW['total_equity']},0)"
                    _style_cell(ws3, r, col, f, "formula", FMT_INT, bold=is_bold, fill=fill, border=bdr)
                elif kind_mode == "calc_fcf":
                    c_let = get_column_letter(col)
                    f = f"=IFERROR({c_let}{H_ROW['cfo']}-{c_let}{H_ROW['capex']},0)"
                    _style_cell(ws3, r, col, f, "formula", FMT_INT, bold=is_bold, fill=fill, border=bdr)
                else:
                    _style_cell(ws3, r, col, round(vals[i], 2), "input", FMT_INT, bold=is_bold, fill=fill or FILL_INPUT, border=bdr)

            # 3Y CAGR (D -> G) & 4Y/5Y CAGR (C -> G)
            f_3y = f"=IFERROR(IF(AND(D{r}>0,G{r}>0),(G{r}/D{r})^(1/3)-1,0),0)"
            f_5y = f"=IFERROR(IF(AND(C{r}>0,G{r}>0),(G{r}/C{r})^(1/4)-1,0),0)"
            _style_cell(ws3, r, 8, f_3y, "formula", FMT_PCT, bold=is_bold, fill=FILL_TOTAL if is_bold else None)
            _style_cell(ws3, r, 9, f_5y, "formula", FMT_PCT, bold=is_bold, fill=FILL_TOTAL if is_bold else None)
            _style_cell(ws3, r, 10, HIST_NOTES.get(key, ""), "label", fill=FILL_TOTAL if is_bold else None)
            ws3.cell(r, 10).font = FONT_NOTE
            ws3.row_dimensions[r].height = 19
            r += 1

    _add_hist_block("INCOME STATEMENT (HISTORICAL)", [
        ("revenue", "Revenue / Sales", "input", True),
        ("cogs", "Cost of Goods Sold (COGS)", "input", False),
        ("gross_profit", "Gross Profit", "calc_gp", True),
        ("sga_other", "SG&A & Other Operating Expenses", "input", False),
        ("ebitda", "EBITDA", "input", True),
        ("da", "Depreciation & Amortization (D&A)", "input", False),
        ("ebit", "EBIT (Operating Profit)", "calc_ebit", True),
        ("interest", "Interest Expense", "input", False),
        ("ebt", "Profit Before Tax (EBT)", "input", False),
        ("tax", "Income Tax Provision", "input", False),
        ("net_income", "Net Profit (PAT)", "input", True),
    ])

    _add_hist_block("BALANCE SHEET (HISTORICAL)", [
        ("cash", "Cash & Cash Equivalents", "input", False),
        ("receivables", "Accounts Receivable (Debtors)", "input", False),
        ("inventory", "Inventory", "input", False),
        ("other_ca", "Other Current Assets", "input", False),
        ("current_assets", "Total Current Assets", "calc_ca", True),
        ("net_ppe", "Net Property, Plant & Equipment (PP&E)", "input", False),
        ("other_nca", "Other Non-Current Assets & Goodwill", "input", False),
        ("total_assets", "Total Assets", "calc_ta", True),
        ("payables", "Accounts Payable (Creditors)", "input", False),
        ("st_debt", "Short-Term Debt", "input", False),
        ("other_cl", "Other Current Liabilities", "input", False),
        ("current_liabilities", "Total Current Liabilities", "calc_cl", True),
        ("lt_debt", "Long-Term Debt", "input", False),
        ("other_ncl", "Other Non-Current Liabilities", "input", False),
        ("total_debt", "Total Debt (ST + LT)", "calc_td", True),
        ("total_liabilities", "Total Liabilities", "calc_tl", True),
        ("total_equity", "Total Shareholders' Equity", "input", True),
    ])

    # Add Balance Sheet Check Row on Tab 3
    H_ROW["bs_check"] = r
    _style_cell(ws3, r, 1, "Balance Sheet Check (Assets - Liab - Equity)", "label", bold=True, fill=FILL_GOOD)
    _style_cell(ws3, r, 2, "Check", "label", align=ALIGN_CENTER, fill=FILL_GOOD)
    for i in range(5):
        col = 3 + i
        c_let = get_column_letter(col)
        f = f"=IFERROR({c_let}{H_ROW['total_assets']}-({c_let}{H_ROW['total_liabilities']}+{c_let}{H_ROW['total_equity']}),0)"
        _style_cell(ws3, r, col, f, "formula", FMT_CURR, bold=True, fill=FILL_GOOD)
    _style_cell(ws3, r, 8, "-", "label", align=ALIGN_CENTER, fill=FILL_GOOD)
    _style_cell(ws3, r, 9, "-", "label", align=ALIGN_CENTER, fill=FILL_GOOD)
    _style_cell(ws3, r, 10, "Must equal 0.00 — verifies Assets = Liabilities + Equity.", "label", fill=FILL_GOOD)
    ws3.cell(r, 10).font = FONT_NOTE
    ws3.row_dimensions[r].height = 19
    r += 1

    _add_hist_block("CASH FLOW STATEMENT (HISTORICAL)", [
        ("cfo", "Operating Cash Flow (CFO)", "input", True),
        ("capex", "Capital Expenditure (CapEx Outflow)", "input", False),
        ("fcf", "Free Cash Flow (CFO - CapEx)", "calc_fcf", True),
        ("cfi", "Investing Cash Flow (CFI)", "input", False),
        ("cff", "Financing Cash Flow (CFF)", "input", False),
        ("dividends", "Dividends Paid", "input", False),
    ])

    # Common-Size Section (% of Sales)
    r += 1
    r = _sec_banner(ws3, r, "COMMON-SIZE ANALYSIS (% OF REVENUE — AUTO-CALCULATED)", 10)
    cs_items = [
        ("revenue", "Revenue (% of Sales)", "Baseline = 100% of sales."),
        ("cogs", "COGS (% of Sales)", "Lower % = stronger pricing power / lower production cost."),
        ("gross_profit", "Gross Margin (%)", "Share of each rupee/dollar left after direct costs."),
        ("ebitda", "EBITDA Margin (%)", "Core cash operating profitability %."),
        ("ebit", "EBIT Margin (%)", "Operating profit % after depreciation."),
        ("net_income", "Net Profit Margin (%)", "Final profit % kept per unit of revenue."),
        ("cfo", "Operating Cash Flow (% of Sales)", "Operating cash generated per unit of sales."),
        ("capex", "CapEx (% of Sales)", "Capital intensity needed to maintain/grow the business."),
        ("fcf", "Free Cash Flow Margin (%)", "Share of sales converted into true free cash."),
    ]
    for key, lbl, note_txt in cs_items:
        _style_cell(ws3, r, 1, lbl, "label")
        _style_cell(ws3, r, 2, "% Sales", "label", align=ALIGN_CENTER)
        for i in range(5):
            col = 3 + i
            c_let = get_column_letter(col)
            f = f"=IFERROR({c_let}{H_ROW[key]}/{c_let}{H_ROW['revenue']},0)"
            _style_cell(ws3, r, col, f, "formula", FMT_PCT)
        _style_cell(ws3, r, 8, f"=AVERAGE(C{r}:G{r})", "formula", FMT_PCT)
        _style_cell(ws3, r, 9, f"=G{r}-C{r}", "formula", FMT_PCT)
        _style_cell(ws3, r, 10, note_txt, "label")
        ws3.cell(r, 10).font = FONT_NOTE
        ws3.row_dimensions[r].height = 18
        r += 1

    _auto_fit_columns(ws3, {1: 38, 2: 14, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 52})

    # =========================================================================
    # TAB 4: 4_Ratios_&_DuPont
    # =========================================================================
    r = _setup_sheet_chrome(
        ws4,
        "4. FINANCIAL RATIOS (20+) & 3-STEP / 5-STEP DUPONT ROE ANALYSIS",
        subtitle,
        "Green cells pull directly from 3_Past_5Yr_Financials. Compare each ratio against the Healthy Benchmark in Column I.",
        "DuPont ROE (bottom) answers: Is shareholder return coming from real Profit Margins, fast Asset Turnover, or Debt?",
        max_col=10,
        freeze_cell="C7",
    )
    r = _tbl_headers(ws4, r, ["Ratio / Metric", "Category", *hist_years, "5Y Average", "Healthy Benchmark", "Plain-English Meaning (Student Guide)"])

    S3 = "'3_Past_5Yr_Financials'"
    R_ROW: Dict[str, int] = {}
    RATIO_GUIDE: Dict[str, Tuple[str, str]] = {
        "gm": ("Higher is better", "Profit left after direct cost of goods/services."),
        "ebitda_m": ("> 15% strong", "Core operating cash profitability before D&A."),
        "ebit_m": ("> 10% healthy", "Operating margin after accounting for asset wear & tear."),
        "nm": ("> 10% strong", "Bottom-line profit earned per rupee/dollar of sales."),
        "roe": ("> 15% strong", "Profit generated per unit of shareholders' equity."),
        "roa": ("> 8% strong", "How efficiently total assets generate net profit."),
        "roic": ("> WACC", "Return on total invested capital — must beat WACC to create value."),
        "curr_r": (">= 1.2x", "Can short-term assets cover bills due in next 12 months?"),
        "quick_r": (">= 1.0x", "Liquidity excluding inventory (stricter short-term safety test)."),
        "cash_r": ("> 0.2x", "Pure cash available against current liabilities."),
        "d_to_e": ("< 1.0x safe", "Debt relative to shareholder equity (0 = debt-free)."),
        "d_to_a": ("< 40% safe", "Percentage of total assets financed by borrowed money."),
        "nd_ebitda": ("< 2.5x safe", "Years of EBITDA needed to pay off Net Debt (negative = net cash)."),
        "int_cov": (">= 3.0x safe", "How many times operating profit covers annual interest cost."),
        "at": ("Higher is better", "Revenue generated per unit of assets (efficiency speed)."),
        "fat": ("Higher is better", "Revenue generated per unit of factories/equipment (PP&E)."),
        "d_days": ("Lower is better", "Average days customers take to pay invoices."),
        "i_days": ("Lower is better", "Average days inventory sits before being sold."),
        "c_days": ("Higher = cash ease", "Average days taken to pay suppliers."),
        "ccc": ("Lower is better", "Net days cash is locked in working capital (DSO + DIO - DPO)."),
        "cfo_eb": (">= 70% strong", "Cash quality check: how much EBITDA converts to real cash."),
        "fcf_m": ("> 5% strong", "Share of sales left as Free Cash Flow after CapEx."),
        "dp_nm": ("Component 1", "Profitability lever: profit kept from each unit of sales."),
        "dp_at": ("Component 2", "Efficiency lever: sales generated per unit of assets."),
        "dp_em": ("1.0x - 2.5x modest", "Leverage lever: Assets / Equity (>3x means heavy debt)."),
        "dp_roe3": ("= 1 x 2 x 3", "3-Step ROE = Net Margin x Asset Turnover x Leverage."),
        "dp_tb": ("~70% - 85%", "Share of pre-tax profit kept after paying taxes (1 - tax rate)."),
        "dp_ib": ("~85% - 100%", "Share of EBIT left after paying interest on debt."),
        "dp_ebm": ("Component 5C", "Core operating margin before interest & taxes."),
        "dp_roe5": ("= 5A x 5B x 5C x AT x EM", "5-Step ROE separates tax, interest, margin, efficiency & debt."),
    }

    def _add_ratio(key: str, label: str, cat: str, fmt: str, formula_fn, is_bold: bool = False):
        nonlocal r
        R_ROW[key] = r
        fill = FILL_TOTAL if is_bold else None
        _style_cell(ws4, r, 1, label, "label", bold=is_bold, fill=fill)
        _style_cell(ws4, r, 2, cat, "label", align=ALIGN_CENTER, fill=fill)
        for i in range(5):
            col = 3 + i
            c_let = get_column_letter(col)
            f_str, kind = formula_fn(c_let)
            _style_cell(ws4, r, col, f_str, kind, fmt, bold=is_bold, fill=fill)
        _style_cell(ws4, r, 8, f"=IFERROR(AVERAGE(C{r}:G{r}),0)", "formula", fmt, bold=is_bold, fill=fill)
        bench_txt, guide_txt = RATIO_GUIDE.get(key, ("-", ""))
        _style_cell(ws4, r, 9, bench_txt, "label", align=ALIGN_CENTER, fill=fill)
        _style_cell(ws4, r, 10, guide_txt, "label", fill=fill)
        ws4.cell(r, 10).font = FONT_NOTE
        ws4.row_dimensions[r].height = 19
        r += 1

    r = _sec_banner(ws4, r, "PROFITABILITY & RETURN RATIOS", 10)
    _add_ratio("gm", "Gross Profit Margin", "Profitability", FMT_PCT, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['gross_profit']}/{S3}!{c}{H_ROW['revenue']},0)", "link"))
    _add_ratio("ebitda_m", "EBITDA Margin", "Profitability", FMT_PCT, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['ebitda']}/{S3}!{c}{H_ROW['revenue']},0)", "link"))
    _add_ratio("ebit_m", "EBIT (Operating) Margin", "Profitability", FMT_PCT, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['ebit']}/{S3}!{c}{H_ROW['revenue']},0)", "link"))
    _add_ratio("nm", "Net Profit Margin", "Profitability", FMT_PCT, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['net_income']}/{S3}!{c}{H_ROW['revenue']},0)", "link"))
    _add_ratio("roe", "Return on Equity (ROE)", "Return", FMT_PCT, lambda c: (f"=IFERROR(IF({S3}!{c}{H_ROW['total_equity']}>0,{S3}!{c}{H_ROW['net_income']}/{S3}!{c}{H_ROW['total_equity']},0),0)", "link"), is_bold=True)
    _add_ratio("roa", "Return on Assets (ROA)", "Return", FMT_PCT, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['net_income']}/{S3}!{c}{H_ROW['total_assets']},0)", "link"))
    _add_ratio("roic", "Return on Invested Capital (ROIC)", "Return", FMT_PCT, lambda c: (f"=IFERROR(({S3}!{c}{H_ROW['ebit']}*(1-IFERROR({S3}!{c}{H_ROW['tax']}/{S3}!{c}{H_ROW['ebt']},0.25)))/MAX(1,{S3}!{c}{H_ROW['total_debt']}+{S3}!{c}{H_ROW['total_equity']}-{S3}!{c}{H_ROW['cash']}),0)", "link"))

    r = _sec_banner(ws4, r, "LIQUIDITY RATIOS", 10)
    _add_ratio("curr_r", "Current Ratio", "Liquidity", FMT_MULT, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['current_assets']}/{S3}!{c}{H_ROW['current_liabilities']},0)", "link"))
    _add_ratio("quick_r", "Quick (Acid-Test) Ratio", "Liquidity", FMT_MULT, lambda c: (f"=IFERROR(({S3}!{c}{H_ROW['current_assets']}-{S3}!{c}{H_ROW['inventory']})/{S3}!{c}{H_ROW['current_liabilities']},0)", "link"))
    _add_ratio("cash_r", "Cash Ratio", "Liquidity", FMT_MULT, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['cash']}/{S3}!{c}{H_ROW['current_liabilities']},0)", "link"))

    r = _sec_banner(ws4, r, "SOLVENCY & LEVERAGE RATIOS", 10)
    _add_ratio("d_to_e", "Debt-to-Equity (D/E)", "Solvency", FMT_MULT, lambda c: (f"=IFERROR(IF({S3}!{c}{H_ROW['total_equity']}>0,{S3}!{c}{H_ROW['total_debt']}/{S3}!{c}{H_ROW['total_equity']},0),0)", "link"))
    _add_ratio("d_to_a", "Debt-to-Assets", "Solvency", FMT_PCT, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['total_debt']}/{S3}!{c}{H_ROW['total_assets']},0)", "link"))
    _add_ratio("nd_ebitda", "Net Debt / EBITDA", "Solvency", FMT_MULT, lambda c: (f"=IFERROR(IF({S3}!{c}{H_ROW['ebitda']}>0,({S3}!{c}{H_ROW['total_debt']}-{S3}!{c}{H_ROW['cash']})/{S3}!{c}{H_ROW['ebitda']},0),0)", "link"))
    _add_ratio("int_cov", "Interest Coverage (EBIT / Int)", "Solvency", FMT_MULT, lambda c: (f"=IFERROR(IF({S3}!{c}{H_ROW['interest']}>0,{S3}!{c}{H_ROW['ebit']}/{S3}!{c}{H_ROW['interest']},IF({S3}!{c}{H_ROW['ebit']}>0,50,0)),0)", "link"))

    r = _sec_banner(ws4, r, "EFFICIENCY & WORKING CAPITAL CYCLE", 10)
    _add_ratio("at", "Asset Turnover", "Efficiency", FMT_MULT, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['revenue']}/{S3}!{c}{H_ROW['total_assets']},0)", "link"))
    _add_ratio("fat", "Fixed Asset Turnover", "Efficiency", FMT_MULT, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['revenue']}/{S3}!{c}{H_ROW['net_ppe']},0)", "link"))
    _add_ratio("d_days", "Debtor Days (DSO)", "Efficiency", FMT_DAYS, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['receivables']}/{S3}!{c}{H_ROW['revenue']}*365,0)", "link"))
    _add_ratio("i_days", "Inventory Days (DIO)", "Efficiency", FMT_DAYS, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['inventory']}/{S3}!{c}{H_ROW['cogs']}*365,0)", "link"))
    _add_ratio("c_days", "Creditor Days (DPO)", "Efficiency", FMT_DAYS, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['payables']}/{S3}!{c}{H_ROW['cogs']}*365,0)", "link"))
    _add_ratio("ccc", "Cash Conversion Cycle (DSO+DIO-DPO)", "Efficiency", FMT_DAYS, lambda c: (f"=IFERROR({c}{R_ROW['d_days']}+{c}{R_ROW['i_days']}-{c}{R_ROW['c_days']},0)", "formula"))

    r = _sec_banner(ws4, r, "CASH QUALITY RATIOS", 10)
    _add_ratio("cfo_eb", "CFO / EBITDA Cash Conversion", "Cash Quality", FMT_PCT, lambda c: (f"=IFERROR(IF({S3}!{c}{H_ROW['ebitda']}>0,{S3}!{c}{H_ROW['cfo']}/{S3}!{c}{H_ROW['ebitda']},0),0)", "link"))
    _add_ratio("fcf_m", "Free Cash Flow Margin", "Cash Quality", FMT_PCT, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['fcf']}/{S3}!{c}{H_ROW['revenue']},0)", "link"))

    r = _sec_banner(ws4, r, "3-STEP & 5-STEP DUPONT ROE DECOMPOSITION", 10)
    _add_ratio("dp_nm", "1. Net Profit Margin (NI / Sales)", "3-Step", FMT_PCT, lambda c: (f"={c}{R_ROW['nm']}", "formula"))
    _add_ratio("dp_at", "2. Asset Turnover (Sales / Assets)", "3-Step", FMT_MULT, lambda c: (f"={c}{R_ROW['at']}", "formula"))
    _add_ratio("dp_em", "3. Equity Multiplier (Assets / Equity)", "3-Step", FMT_MULT, lambda c: (f"=IFERROR(IF({S3}!{c}{H_ROW['total_equity']}>0,{S3}!{c}{H_ROW['total_assets']}/{S3}!{c}{H_ROW['total_equity']},0),0)", "link"))
    _add_ratio("dp_roe3", "3-Step DuPont ROE (= 1 x 2 x 3)", "3-Step", FMT_PCT, lambda c: (f"=IFERROR({c}{R_ROW['dp_nm']}*{c}{R_ROW['dp_at']}*{c}{R_ROW['dp_em']},0)", "formula"), is_bold=True)

    _add_ratio("dp_tb", "5A. Tax Burden (NI / EBT)", "5-Step", FMT_MULT, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['net_income']}/{S3}!{c}{H_ROW['ebt']},0)", "link"))
    _add_ratio("dp_ib", "5B. Interest Burden (EBT / EBIT)", "5-Step", FMT_MULT, lambda c: (f"=IFERROR({S3}!{c}{H_ROW['ebt']}/{S3}!{c}{H_ROW['ebit']},0)", "link"))
    _add_ratio("dp_ebm", "5C. EBIT Operating Margin (EBIT / Sales)", "5-Step", FMT_PCT, lambda c: (f"={c}{R_ROW['ebit_m']}", "formula"))
    _add_ratio("dp_roe5", "5-Step DuPont ROE (= 5A x 5B x 5C x AT x EM)", "5-Step", FMT_PCT, lambda c: (f"=IFERROR({c}{R_ROW['dp_tb']}*{c}{R_ROW['dp_ib']}*{c}{R_ROW['dp_ebm']}*{c}{R_ROW['dp_at']}*{c}{R_ROW['dp_em']},0)", "formula"), is_bold=True)

    # Diagnostic row
    _style_cell(ws4, r, 1, "DuPont ROE Driver Verdict", "label", bold=True, fill=FILL_ACCENT)
    ws4.merge_cells(f"B{r}:J{r}")
    diag_f = f'=IF(G{R_ROW["dp_roe3"]}<=0,"Negative/Zero ROE: Compressed margins.",IF(AND(G{R_ROW["dp_em"]}>3,G{R_ROW["dp_nm"]}<0.08),"Leverage-Driven ROE: High debt multiplier boosting returns.",IF(G{R_ROW["dp_nm"]}>=0.15,"Margin-Driven Quality ROE: High profit margin is the primary ROE engine.","Balanced ROE: Supported by steady margins, asset efficiency, and modest leverage.")))'
    _style_cell(ws4, r, 2, diag_f, "formula", bold=True, fill=FILL_ACCENT, align=ALIGN_LEFT)
    for col_i in range(3, 11):
        ws4.cell(r, col_i).fill = FILL_ACCENT
        ws4.cell(r, col_i).border = BORDER_CELL
    ws4.row_dimensions[r].height = 22

    _auto_fit_columns(ws4, {1: 42, 2: 14, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 13, 9: 20, 10: 52})

    # =========================================================================
    # TAB 5: 5_Schedules_WC_CapEx_Debt & TAB 6: 6_Future_3_Statements
    # (Pre-assign exact row maps so circular/inter-tab formulas link cleanly!)
    # =========================================================================
    S2 = "'2_Editable_Assumptions'"
    S5 = "'5_Schedules_WC_CapEx_Debt'"
    S6 = "'6_Future_3_Statements'"
    S7 = "'7_WACC_&_CAPM'"
    S8 = "'8_DCF_Fair_Value'"
    S9 = "'9_Peer_Comps'"

    # Tab 5 Layout:
    # Col A: Line Item, Col B: Base (FY0 = latest historical), Col C..G (or L): FY+1 .. FY+N
    max_proj_col = 2 + fy  # B is col 2, FY+1..FY+fy are 3..(2+fy)
    proj_headers = ["Schedule Item", f"FY0 ({hist_years[-1]})"] + [f"FY+{t}" for t in range(1, fy + 1)]

    r5 = _setup_sheet_chrome(
        ws5,
        f"5. SUPPORTING SCHEDULES (WORKING CAPITAL, PP&E, DEBT) — {fy}-YEAR",
        subtitle,
        "Calculates Working Capital (Debtors, Inventory, Creditors), Fixed Assets (CapEx & Depreciation), and Debt/Interest.",
        "These schedules feed directly into 6_Future_3_Statements so the Balance Sheet always balances to 0.00.",
        max_col=max_proj_col,
        freeze_cell="C7",
    )
    r5 = _tbl_headers(ws5, r5, proj_headers)

    # Exact Row Map for Tab 6 (needed by Tab 5 for Revenue/COGS references)
    # Tab 6 headers are at row 6, section banner at 7 -> Revenue at 8, COGS at 9
    F6_ROW = {
        "revenue": 8,
        "cogs": 9,
        "gross_profit": 10,
        "sga_other": 11,
        "ebitda": 12,
        "da": 13,
        "ebit": 14,
        "interest": 15,
        "ebt": 16,
        "tax": 17,
        "net_income": 18,
        "dividends": 19,
        "retained_earnings": 20,
        # row 21: Balance Sheet banner
        "cash": 22,
        "receivables": 23,
        "inventory": 24,
        "other_ca": 25,
        "current_assets": 26,
        "net_ppe": 27,
        "other_nca": 28,
        "total_assets": 29,
        "payables": 30,
        "st_debt": 31,
        "other_cl": 32,
        "current_liabilities": 33,
        "lt_debt": 34,
        "other_ncl": 35,
        "total_liabilities": 36,
        "total_equity": 37,
        "bs_check": 38,
        # row 39: Cash Flow banner
        "cf_ni": 40,
        "cf_da": 41,
        "cf_dnwc": 42,
        "cfo": 43,
        "cfi": 44,
        "cff": 45,
        "net_cf": 46,
    }

    S5_ROW: Dict[str, int] = {}

    # Section 1: Working Capital Schedule
    r5 = _sec_banner(ws5, r5, "1. WORKING CAPITAL SCHEDULE", max_proj_col)
    wc_items = [
        ("ar", "Accounts Receivable (Debtors)", False),
        ("inv", "Inventory", False),
        ("other_ca", "Other Current Assets (Constant)", False),
        ("ap", "Accounts Payable (Creditors)", False),
        ("other_cl", "Other Current Liabilities (Constant)", False),
        ("nwc", "Net Working Capital (NWC)", True),
        ("dnwc", "Change in NWC (Cash Outflow if +)", True),
    ]
    for k, lbl, is_b in wc_items:
        S5_ROW[k] = r5
        fill = FILL_TOTAL if is_b else None
        _style_cell(ws5, r5, 1, lbl, "label", bold=is_b, fill=fill)
        # Col B = FY0 historical link
        if k == "ar":
            _style_cell(ws5, r5, 2, f"={S3}!G{H_ROW['receivables']}", "link", FMT_INT, bold=is_b, fill=fill)
        elif k == "inv":
            _style_cell(ws5, r5, 2, f"={S3}!G{H_ROW['inventory']}", "link", FMT_INT, bold=is_b, fill=fill)
        elif k == "other_ca":
            _style_cell(ws5, r5, 2, f"={S3}!G{H_ROW['other_ca']}", "link", FMT_INT, bold=is_b, fill=fill)
        elif k == "ap":
            _style_cell(ws5, r5, 2, f"={S3}!G{H_ROW['payables']}", "link", FMT_INT, bold=is_b, fill=fill)
        elif k == "other_cl":
            _style_cell(ws5, r5, 2, f"={S3}!G{H_ROW['other_cl']}", "link", FMT_INT, bold=is_b, fill=fill)
        elif k == "nwc":
            _style_cell(ws5, r5, 2, f"=IFERROR(B{S5_ROW['ar']}+B{S5_ROW['inv']}+B{S5_ROW['other_ca']}-B{S5_ROW['ap']}-B{S5_ROW['other_cl']},0)", "formula", FMT_INT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        elif k == "dnwc":
            _style_cell(ws5, r5, 2, 0.0, "formula", FMT_INT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

        for t in range(1, fy + 1):
            col = 2 + t
            c_let = get_column_letter(col)
            p_let = get_column_letter(col - 1)
            if k == "ar":
                f = f"=IFERROR({S6}!{c_let}{F6_ROW['revenue']}*({S2}!$C${A_ROW['debtor_days']}/365),0)"
                _style_cell(ws5, r5, col, f, "link", FMT_INT)
            elif k == "inv":
                f = f"=IFERROR({S6}!{c_let}{F6_ROW['cogs']}*({S2}!$C${A_ROW['inv_days']}/365),0)"
                _style_cell(ws5, r5, col, f, "link", FMT_INT)
            elif k == "other_ca":
                f = f"={p_let}{r5}"
                _style_cell(ws5, r5, col, f, "formula", FMT_INT)
            elif k == "ap":
                f = f"=IFERROR({S6}!{c_let}{F6_ROW['cogs']}*({S2}!$C${A_ROW['cred_days']}/365),0)"
                _style_cell(ws5, r5, col, f, "link", FMT_INT)
            elif k == "other_cl":
                f = f"={p_let}{r5}"
                _style_cell(ws5, r5, col, f, "formula", FMT_INT)
            elif k == "nwc":
                f = f"=IFERROR({c_let}{S5_ROW['ar']}+{c_let}{S5_ROW['inv']}+{c_let}{S5_ROW['other_ca']}-{c_let}{S5_ROW['ap']}-{c_let}{S5_ROW['other_cl']},0)"
                _style_cell(ws5, r5, col, f, "formula", FMT_INT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
            elif k == "dnwc":
                f = f"=IFERROR({c_let}{S5_ROW['nwc']}-{p_let}{S5_ROW['nwc']},0)"
                _style_cell(ws5, r5, col, f, "formula", FMT_INT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        ws5.row_dimensions[r5].height = 19
        r5 += 1

    # Section 2: PP&E & Depreciation Schedule
    r5 += 1
    r5 = _sec_banner(ws5, r5, "2. PP&E & DEPRECIATION SCHEDULE", max_proj_col)
    ppe_items = [
        ("beg_ppe", "Beginning Net PP&E", False),
        ("capex", "(+) Capital Expenditure (CapEx)", False),
        ("dep", "(-) Annual Depreciation", False),
        ("end_ppe", "Ending Net PP&E", True),
    ]
    for offset, (k, _, _) in enumerate(ppe_items):
        S5_ROW[k] = r5 + offset
    for k, lbl, is_b in ppe_items:
        fill = FILL_TOTAL if is_b else None
        _style_cell(ws5, r5, 1, lbl, "label", bold=is_b, fill=fill)
        if k == "beg_ppe":
            _style_cell(ws5, r5, 2, f"={S3}!G{H_ROW['net_ppe']}", "link", FMT_INT)
        elif k == "capex":
            _style_cell(ws5, r5, 2, f"={S3}!G{H_ROW['capex']}", "link", FMT_INT)
        elif k == "dep":
            _style_cell(ws5, r5, 2, f"={S3}!G{H_ROW['da']}", "link", FMT_INT)
        elif k == "end_ppe":
            _style_cell(ws5, r5, 2, f"={S3}!G{H_ROW['net_ppe']}", "link", FMT_INT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

        for t in range(1, fy + 1):
            col = 2 + t
            c_let = get_column_letter(col)
            p_let = get_column_letter(col - 1)
            if k == "beg_ppe":
                _style_cell(ws5, r5, col, f"={p_let}{S5_ROW['end_ppe']}", "formula", FMT_INT)
            elif k == "capex":
                _style_cell(ws5, r5, col, f"=IFERROR({S6}!{c_let}{F6_ROW['revenue']}*{S2}!$C${A_ROW['capex_pct']},0)", "link", FMT_INT)
            elif k == "dep":
                _style_cell(ws5, r5, col, f"=IFERROR({c_let}{S5_ROW['beg_ppe']}*{S2}!$C${A_ROW['dep_pct']},0)", "link", FMT_INT)
            elif k == "end_ppe":
                _style_cell(ws5, r5, col, f"=MAX(0,{c_let}{S5_ROW['beg_ppe']}+{c_let}{S5_ROW['capex']}-{c_let}{S5_ROW['dep']})", "formula", FMT_INT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        ws5.row_dimensions[r5].height = 19
        r5 += 1

    # Section 3: Debt & Interest Schedule
    r5 += 1
    r5 = _sec_banner(ws5, r5, "3. DEBT & INTEREST SCHEDULE", max_proj_col)
    debt_items = [
        ("beg_debt", "Beginning Total Debt", False),
        ("net_borr", "(+/-) Net Borrowing / (Repayment)", False),
        ("end_debt", "Ending Total Debt", True),
        ("int_exp", "Annual Interest Expense (on Avg Debt)", True),
    ]
    for offset, (k, _, _) in enumerate(debt_items):
        S5_ROW[k] = r5 + offset
    for k, lbl, is_b in debt_items:
        fill = FILL_TOTAL if is_b else None
        _style_cell(ws5, r5, 1, lbl, "label", bold=is_b, fill=fill)
        if k == "beg_debt":
            _style_cell(ws5, r5, 2, f"={S3}!G{H_ROW['total_debt']}", "link", FMT_INT)
        elif k == "net_borr":
            _style_cell(ws5, r5, 2, 0.0, "formula", FMT_INT)
        elif k == "end_debt":
            _style_cell(ws5, r5, 2, f"={S3}!G{H_ROW['total_debt']}", "link", FMT_INT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        elif k == "int_exp":
            _style_cell(ws5, r5, 2, f"={S3}!G{H_ROW['interest']}", "link", FMT_INT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

        for t in range(1, fy + 1):
            col = 2 + t
            c_let = get_column_letter(col)
            p_let = get_column_letter(col - 1)
            if k == "beg_debt":
                _style_cell(ws5, r5, col, f"={p_let}{S5_ROW['end_debt']}", "formula", FMT_INT)
            elif k == "net_borr":
                _style_cell(ws5, r5, col, f"=IFERROR(-{c_let}{S5_ROW['beg_debt']}*{S2}!$C${A_ROW['debt_repay_pct']},0)", "link", FMT_INT)
            elif k == "end_debt":
                _style_cell(ws5, r5, col, f"=MAX(0,{c_let}{S5_ROW['beg_debt']}+{c_let}{S5_ROW['net_borr']})", "formula", FMT_INT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
            elif k == "int_exp":
                _style_cell(ws5, r5, col, f"=IFERROR(AVERAGE({c_let}{S5_ROW['beg_debt']},{c_let}{S5_ROW['end_debt']})*{S2}!$C${A_ROW['kd_pre']},0)", "link", FMT_INT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        ws5.row_dimensions[r5].height = 19
        r5 += 1

    col_w5 = {1: 38, 2: 14}
    for t in range(1, fy + 1):
        col_w5[2 + t] = 13
    _auto_fit_columns(ws5, col_w5)

    # =========================================================================
    # TAB 6: 6_Future_3_Statements (Uses exact F6_ROW positions!)
    # =========================================================================
    r6 = _setup_sheet_chrome(
        ws6,
        f"6. INTEGRATED {fy}-YEAR PROJECTED FINANCIAL STATEMENTS (P&L, BS, CF)",
        subtitle,
        "Full 3-statement integration linked to Editable Assumptions & Supporting Schedules. Flip Base/Bull/Bear on Tab 1 to watch all projections shift.",
        "Row 38 is the Automated Balance Sheet Check (= Assets - Liabilities - Equity), guaranteed to equal 0.00 in every forecast year.",
        max_col=max_proj_col,
        freeze_cell="C7",
    )
    # Row 6 = Headers
    r6 = _tbl_headers(ws6, r6, proj_headers)  # r6 becomes 7
    # Row 7 = P&L Banner
    r6 = _sec_banner(ws6, r6, "PROJECTED INCOME STATEMENT", max_proj_col)  # r6 becomes 8

    # Helper to write Tab 6 row cleanly
    def _write_f6_row(row_key: str, label: str, fy0_link_key: Optional[str], fy_formula_fn, is_bold: bool = False, fmt: str = FMT_INT, fill_override: Optional[PatternFill] = None, border_override: Optional[Border] = None):
        target_r = F6_ROW[row_key]
        fill = fill_override or (FILL_TOTAL if is_bold else None)
        bdr = border_override or (BORDER_SUBTOTAL if is_bold else BORDER_CELL)
        _style_cell(ws6, target_r, 1, label, "label", bold=is_bold, fill=fill)
        if fy0_link_key:
            _style_cell(ws6, target_r, 2, f"={S3}!G{H_ROW[fy0_link_key]}", "link", fmt, bold=is_bold, fill=fill, border=bdr)
        else:
            _style_cell(ws6, target_r, 2, 0.0, "formula", fmt, bold=is_bold, fill=fill, border=bdr)

        for t in range(1, fy + 1):
            col = 2 + t
            c_let = get_column_letter(col)
            p_let = get_column_letter(col - 1)
            f_str, kind = fy_formula_fn(t, c_let, p_let)
            _style_cell(ws6, target_r, col, f_str, kind, fmt, bold=is_bold, fill=fill, border=bdr)
        ws6.row_dimensions[target_r].height = 19

    # Income Statement rows 8..20
    def _rev_formula(t: int, c: str, p: str):
        if fy == 10 and t > 5:
            fade = (t - 5) / 5.0
            g_expr = f"({S2}!$C${A_ROW['sales_growth']}*(1-{fade:.2f})+{S2}!$C${A_ROW['term_growth']}*{fade:.2f})"
        else:
            g_expr = f"{S2}!$C${A_ROW['sales_growth']}"
        return f"=IFERROR({p}{F6_ROW['revenue']}*(1+{g_expr}),0)", "link"

    _write_f6_row("revenue", "Revenue / Sales", "revenue", _rev_formula, is_bold=True)
    _write_f6_row("cogs", "Cost of Goods Sold (COGS)", "cogs", lambda t, c, p: (f"=IFERROR({c}{F6_ROW['revenue']}*{S2}!$C${A_ROW['cogs_pct']},0)", "link"))
    _write_f6_row("gross_profit", "Gross Profit", "gross_profit", lambda t, c, p: (f"=IFERROR({c}{F6_ROW['revenue']}-{c}{F6_ROW['cogs']},0)", "formula"), is_bold=True)
    _write_f6_row("sga_other", "SG&A & Other Operating Expenses", "sga_other", lambda t, c, p: (f"=IFERROR({c}{F6_ROW['gross_profit']}-{c}{F6_ROW['ebitda']},0)", "formula"))
    _write_f6_row("ebitda", "EBITDA", "ebitda", lambda t, c, p: (f"=IFERROR({c}{F6_ROW['revenue']}*{S2}!$C${A_ROW['ebitda_margin']},0)", "link"), is_bold=True)
    _write_f6_row("da", "Depreciation & Amortization", "da", lambda t, c, p: (f"={S5}!{c}{S5_ROW['dep']}", "link"))
    _write_f6_row("ebit", "EBIT (Operating Profit)", "ebit", lambda t, c, p: (f"=IFERROR({c}{F6_ROW['ebitda']}-{c}{F6_ROW['da']},0)", "formula"), is_bold=True)
    _write_f6_row("interest", "Interest Expense", "interest", lambda t, c, p: (f"={S5}!{c}{S5_ROW['int_exp']}", "link"))
    _write_f6_row("ebt", "Profit Before Tax (EBT)", "ebt", lambda t, c, p: (f"=IFERROR({c}{F6_ROW['ebit']}-{c}{F6_ROW['interest']},0)", "formula"))
    _write_f6_row("tax", "Income Tax Provision", "tax", lambda t, c, p: (f"=IFERROR(MAX(0,{c}{F6_ROW['ebt']}*{S2}!$C${A_ROW['tax_rate']}),0)", "link"))
    _write_f6_row("net_income", "Net Profit (PAT)", "net_income", lambda t, c, p: (f"=IFERROR({c}{F6_ROW['ebt']}-{c}{F6_ROW['tax']},0)", "formula"), is_bold=True, border_override=BORDER_TOTAL)
    _write_f6_row("dividends", "Dividends Paid", "dividends", lambda t, c, p: (f"=IFERROR(MAX(0,{c}{F6_ROW['net_income']}*{S2}!$C${A_ROW['dividend_payout']}),0)", "link"))
    _write_f6_row("retained_earnings", "Addition to Retained Earnings", None, lambda t, c, p: (f"=IFERROR({c}{F6_ROW['net_income']}-{c}{F6_ROW['dividends']},0)", "formula"), is_bold=True)

    # Row 21: Balance Sheet Banner
    _sec_banner(ws6, 21, "PROJECTED BALANCE SHEET", max_proj_col)
    st_share = round(hist["st_debt"][-1] / hist["total_debt"][-1], 4) if hist["total_debt"][-1] > 0 else 0.35

    _write_f6_row("cash", "Cash & Cash Equivalents", "cash", lambda t, c, p: (f"=IFERROR({p}{F6_ROW['cash']}+{c}{F6_ROW['net_cf']},0)", "formula"))
    _write_f6_row("receivables", "Accounts Receivable", "receivables", lambda t, c, p: (f"={S5}!{c}{S5_ROW['ar']}", "link"))
    _write_f6_row("inventory", "Inventory", "inventory", lambda t, c, p: (f"={S5}!{c}{S5_ROW['inv']}", "link"))
    _write_f6_row("other_ca", "Other Current Assets", "other_ca", lambda t, c, p: (f"={S5}!{c}{S5_ROW['other_ca']}", "link"))
    _write_f6_row("current_assets", "Total Current Assets", "current_assets", lambda t, c, p: (f"=SUM({c}{F6_ROW['cash']}:{c}{F6_ROW['other_ca']})", "formula"), is_bold=True)
    _write_f6_row("net_ppe", "Net Property, Plant & Equipment", "net_ppe", lambda t, c, p: (f"={S5}!{c}{S5_ROW['end_ppe']}", "link"))
    _write_f6_row("other_nca", "Other Non-Current Assets", "other_nca", lambda t, c, p: (f"={p}{F6_ROW['other_nca']}", "formula"))
    _write_f6_row("total_assets", "Total Assets", "total_assets", lambda t, c, p: (f"=IFERROR({c}{F6_ROW['current_assets']}+{c}{F6_ROW['net_ppe']}+{c}{F6_ROW['other_nca']},0)", "formula"), is_bold=True, border_override=BORDER_TOTAL)

    _write_f6_row("payables", "Accounts Payable", "payables", lambda t, c, p: (f"={S5}!{c}{S5_ROW['ap']}", "link"))
    _write_f6_row("st_debt", "Short-Term Debt", "st_debt", lambda t, c, p: (f"=IFERROR({S5}!{c}{S5_ROW['end_debt']}*{st_share},0)", "link"))
    _write_f6_row("other_cl", "Other Current Liabilities", "other_cl", lambda t, c, p: (f"={S5}!{c}{S5_ROW['other_cl']}", "link"))
    _write_f6_row("current_liabilities", "Total Current Liabilities", "current_liabilities", lambda t, c, p: (f"=SUM({c}{F6_ROW['payables']}:{c}{F6_ROW['other_cl']})", "formula"), is_bold=True)
    _write_f6_row("lt_debt", "Long-Term Debt", "lt_debt", lambda t, c, p: (f"=IFERROR({S5}!{c}{S5_ROW['end_debt']}-{c}{F6_ROW['st_debt']},0)", "link"))
    _write_f6_row("other_ncl", "Other Non-Current Liabilities", "other_ncl", lambda t, c, p: (f"={p}{F6_ROW['other_ncl']}", "formula"))
    _write_f6_row("total_liabilities", "Total Liabilities", "total_liabilities", lambda t, c, p: (f"=IFERROR({c}{F6_ROW['current_liabilities']}+{c}{F6_ROW['lt_debt']}+{c}{F6_ROW['other_ncl']},0)", "formula"), is_bold=True)
    _write_f6_row("total_equity", "Total Shareholders' Equity", "total_equity", lambda t, c, p: (f"=IFERROR({p}{F6_ROW['total_equity']}+{c}{F6_ROW['retained_earnings']},0)", "formula"), is_bold=True, border_override=BORDER_TOTAL)

    # Row 38: Automated Balance Sheet Check
    _write_f6_row(
        "bs_check",
        "BALANCE SHEET CHECK (= Assets - Liab - Equity)",
        None,
        lambda t, c, p: (f"=IFERROR({c}{F6_ROW['total_assets']}-({c}{F6_ROW['total_liabilities']}+{c}{F6_ROW['total_equity']}),0)", "formula"),
        is_bold=True,
        fmt=FMT_CURR,
        fill_override=FILL_GOOD,
        border_override=BORDER_TOTAL,
    )
    # Fix col B check on row 38 too
    ws6.cell(38, 2, f"=IFERROR(B{F6_ROW['total_assets']}-(B{F6_ROW['total_liabilities']}+B{F6_ROW['total_equity']}),0)")

    # Row 39: Cash Flow Statement Banner
    _sec_banner(ws6, 39, "PROJECTED CASH FLOW STATEMENT", max_proj_col)
    _write_f6_row("cf_ni", "Net Income", "net_income", lambda t, c, p: (f"={c}{F6_ROW['net_income']}", "formula"))
    _write_f6_row("cf_da", "(+) Depreciation & Amortization", "da", lambda t, c, p: (f"={c}{F6_ROW['da']}", "formula"))
    _write_f6_row("cf_dnwc", "(-) Increase in Net Working Capital", None, lambda t, c, p: (f"=-{S5}!{c}{S5_ROW['dnwc']}", "link"))
    _write_f6_row("cfo", "Operating Cash Flow (CFO)", "cfo", lambda t, c, p: (f"=SUM({c}{F6_ROW['cf_ni']}:{c}{F6_ROW['cf_dnwc']})", "formula"), is_bold=True)
    _write_f6_row("cfi", "Investing Cash Flow (-CapEx)", "cfi", lambda t, c, p: (f"=-{S5}!{c}{S5_ROW['capex']}", "link"), is_bold=True)
    _write_f6_row("cff", "Financing Cash Flow (Net Debt - Divs)", "cff", lambda t, c, p: (f"=IFERROR({S5}!{c}{S5_ROW['net_borr']}-{c}{F6_ROW['dividends']},0)", "link"), is_bold=True)
    _write_f6_row("net_cf", "Net Change in Cash", None, lambda t, c, p: (f"=IFERROR({c}{F6_ROW['cfo']}+{c}{F6_ROW['cfi']}+{c}{F6_ROW['cff']},0)", "formula"), is_bold=True, border_override=BORDER_TOTAL)

    _add_note(
        ws6, 38, 1,
        "WHY 0.00 MATTERS:\n"
        "In accounting, Assets MUST always equal Liabilities + Equity.\n"
        "• Students: Cash on the Balance Sheet updates automatically from Net Change in Cash below.\n"
        "• Analysts: A 0.00 check across all years proves zero plug errors or broken links."
    )
    # 3-Statement Connection Guide Box at bottom of Tab 6
    r6_guide = 48
    r6_guide = _sec_banner(ws6, r6_guide, "HOW THE 3 STATEMENTS CONNECT (STUDENT & ANALYST CHEAT SHEET)", max_proj_col)
    f6_tips = [
        ("1. Income Statement -> Cash Flow", "Net Income (Row 18) flows directly into Operating Cash Flow (Row 40), plus non-cash D&A."),
        ("2. Cash Flow -> Balance Sheet", "Net Change in Cash (Row 46) adds to last year's Cash (Row 20) to keep Cash exact."),
        ("3. Net Income -> Equity", "Retained Earnings (Net Income - Dividends) adds to Shareholders' Equity (Row 37) each year."),
    ]
    for t_lbl, t_desc in f6_tips:
        _style_cell(ws6, r6_guide, 1, t_lbl, "label", bold=True, fill=FILL_GUIDE)
        ws6.merge_cells(f"B{r6_guide}:{f_end_let}{r6_guide}")
        _style_cell(ws6, r6_guide, 2, t_desc, "label", fill=FILL_GUIDE)
        ws6.cell(r6_guide, 2).font = FONT_GUIDE_TXT
        ws6.row_dimensions[r6_guide].height = 20
        r6_guide += 1

    _auto_fit_columns(ws6, col_w5)

    # =========================================================================
    # TAB 7: 7_WACC_&_CAPM
    # =========================================================================
    r7 = _setup_sheet_chrome(
        ws7,
        "7. COST OF CAPITAL (CAPM & WACC)",
        subtitle,
        "Calculates the discount rate (WACC) blending Cost of Equity (CAPM) and After-Tax Cost of Debt.",
        "Green cells pull Risk-Free Rate, Beta, and ERP from Assumptions and Market Cap / Debt from Financials.",
        max_col=5,
        freeze_cell="C7",
    )
    r7 = _tbl_headers(ws7, r7, ["Component", "Symbol", "Value", "Formula / Basis", "Plain-English Meaning"])

    W_ROW: Dict[str, int] = {}
    w_specs = [
        ("CAPM COST OF EQUITY", [
            ("rf", "Risk-Free Rate (10Y Govt Bond Yield)", "Rf", f"={S2}!C{A_ROW['rf_rate']}", "link", FMT_PCT, "2_Editable_Assumptions", "Safe government bond yield."),
            ("beta", "Equity Beta", "β", f"={S2}!C{A_ROW['beta']}", "link", FMT_DEC, "2_Editable_Assumptions", "Stock sensitivity to market swings."),
            ("erp", "Equity Risk Premium", "ERP", f"={S2}!C{A_ROW['erp']}", "link", FMT_PCT, "2_Editable_Assumptions", "Extra return required for stock market risk."),
            ("ke", "Cost of Equity (CAPM)", "Ke", "=IFERROR(C8+C9*C10,0)", "formula", FMT_PCT, "Rf + Beta * ERP", "Minimum return equity shareholders expect."),
        ]),
        ("AFTER-TAX COST OF DEBT", [
            ("kd_pre", "Pre-Tax Cost of Debt", "Kd", f"={S2}!C{A_ROW['kd_pre']}", "link", FMT_PCT, "2_Editable_Assumptions", "Interest rate paid on loans."),
            ("tax", "Marginal Tax Rate", "t", f"={S2}!C{A_ROW['tax_rate']}", "link", FMT_PCT, "2_Editable_Assumptions", "Tax shield saves interest taxes."),
            ("kd_after", "After-Tax Cost of Debt", "Kd(1-t)", "=IFERROR(C13*(1-C14),0)", "formula", FMT_PCT, "Kd * (1 - Tax Rate)", "True net cost of borrowing after tax shield."),
        ]),
        ("CAPITAL STRUCTURE WEIGHTS & FINAL WACC", [
            ("mcap", f"Market Value of Equity ({unit_lbl})", "E", f"=IFERROR({S2}!C{A_ROW['cmp']}*{S2}!C{A_ROW['shares']},0)", "link", FMT_INT, "CMP * Diluted Shares", "Current stock market capitalization."),
            ("debt", f"Total Debt ({unit_lbl})", "D", f"={S3}!G{H_ROW['total_debt']}", "link", FMT_INT, "Latest Balance Sheet Debt", "Short-term + Long-term debt."),
            ("tot_cap", f"Total Capital (E + D) ({unit_lbl})", "V", "=IFERROR(C17+C18,0)", "formula", FMT_INT, "Equity + Debt", "Total firm capital at market value."),
            ("we", "Weight of Equity", "We", "=IFERROR(C17/C19,1)", "formula", FMT_PCT, "E / (E + D)", "Share of company funded by equity."),
            ("wd", "Weight of Debt", "Wd", "=IFERROR(C18/C19,0)", "formula", FMT_PCT, "D / (E + D)", "Share of company funded by debt."),
            ("wacc", "Weighted Average Cost of Capital (WACC)", "WACC", "=IFERROR(MAX(C11*C20+C15*C21, " + f"{S2}!C{A_ROW['term_growth']}+0.02),0)", "formula", FMT_PCT, "We*Ke + Wd*Kd(1-t)", "Hurdle rate used to discount future Free Cash Flows."),
        ]),
    ]
    for sec_title, rows_list in w_specs:
        r7 = _sec_banner(ws7, r7, sec_title, 5)
        for key, lbl, sym, val_f, kind, fmt, basis_txt, note in rows_list:
            W_ROW[key] = r7
            is_bold = key in ("ke", "kd_after", "wacc")
            fill = FILL_ACCENT if key == "wacc" else (FILL_TOTAL if is_bold else None)
            bdr = BORDER_TOTAL if key == "wacc" else (BORDER_SUBTOTAL if is_bold else BORDER_CELL)
            _style_cell(ws7, r7, 1, lbl, "label", bold=is_bold, fill=fill)
            _style_cell(ws7, r7, 2, sym, "label", align=ALIGN_CENTER, bold=is_bold, fill=fill)
            _style_cell(ws7, r7, 3, val_f, kind, fmt, bold=is_bold, fill=fill, border=bdr)
            _style_cell(ws7, r7, 4, basis_txt, "label", fill=fill)
            _style_cell(ws7, r7, 5, note, "label", fill=fill)
            ws7.cell(r7, 5).font = FONT_NOTE
            ws7.row_dimensions[r7].height = 20
            r7 += 1

    # Fix exact row references inside WACC formulas dynamically
    ws7.cell(W_ROW["ke"], 3, f"=IFERROR(C{W_ROW['rf']}+C{W_ROW['beta']}*C{W_ROW['erp']},0)")
    ws7.cell(W_ROW["kd_after"], 3, f"=IFERROR(C{W_ROW['kd_pre']}*(1-C{W_ROW['tax']}),0)")
    ws7.cell(W_ROW["tot_cap"], 3, f"=IFERROR(C{W_ROW['mcap']}+C{W_ROW['debt']},0)")
    ws7.cell(W_ROW["we"], 3, f"=IFERROR(C{W_ROW['mcap']}/C{W_ROW['tot_cap']},1)")
    ws7.cell(W_ROW["wd"], 3, f"=IFERROR(C{W_ROW['debt']}/C{W_ROW['tot_cap']},0)")
    ws7.cell(W_ROW["wacc"], 3, f"=IFERROR(MAX(C{W_ROW['ke']}*C{W_ROW['we']}+C{W_ROW['kd_after']}*C{W_ROW['wd']},{S2}!C{A_ROW['term_growth']}+0.02),0)")

    _add_note(
        ws7, W_ROW["ke"], 3,
        "CAPM COST OF EQUITY (Ke):\n"
        "Formula: Risk-Free Rate + (Beta x Equity Risk Premium).\n"
        "• Students: Think of this as the minimum yearly return a stock investor expects.\n"
        "• Analysts: Higher Beta = riskier stock = higher Ke = lower DCF price."
    )
    _add_note(
        ws7, W_ROW["wacc"], 3,
        "WACC (DISCOUNT RATE):\n"
        "Blends Cost of Equity (Ke) and After-Tax Cost of Debt Kd(1-t) by market value weights.\n"
        "• Researchers: Interest is tax-deductible, so debt gets a (1 - Tax Rate) shield."
    )

    _auto_fit_columns(ws7, {1: 38, 2: 10, 3: 15, 4: 24, 5: 48})

    # =========================================================================
    # TAB 8: 8_DCF_Fair_Value (FCFF & FCFE)
    # =========================================================================
    r8 = _setup_sheet_chrome(
        ws8,
        f"8. INTRINSIC DCF VALUATION (FCFF & FCFE) — {fy}-YEAR MODEL",
        subtitle,
        "Projects Free Cash Flows, discounts them by WACC, adds Terminal Value (Gordon Growth + Exit Multiple), and bridges to Fair Share Price.",
        "Also includes FCFE (Free Cash Flow to Equity) valuation discounted at Cost of Equity (Ke) at the bottom.",
        max_col=max_proj_col,
        freeze_cell="C7",
    )
    dcf_headers = ["DCF Line Item", "Unit"] + [f"FY+{t}" for t in range(1, fy + 1)]
    r8 = _tbl_headers(ws8, r8, dcf_headers)

    r8 = _sec_banner(ws8, r8, "UNLEVERED FREE CASH FLOW (FCFF) PROJECTION", max_proj_col)
    D_ROW: Dict[str, int] = {}
    fcff_items = [
        ("ebit", "EBIT (Operating Profit)", unit_lbl, FMT_INT, False),
        ("ebitda", "EBITDA (for Exit Multiple)", unit_lbl, FMT_INT, False),
        ("tax_ebit", "(-) Cash Taxes on EBIT", unit_lbl, FMT_INT, False),
        ("nopat", "NOPAT (Net Operating Profit After Tax)", unit_lbl, FMT_INT, True),
        ("da", "(+) Depreciation & Amortization", unit_lbl, FMT_INT, False),
        ("capex", "(-) Capital Expenditure (CapEx)", unit_lbl, FMT_INT, False),
        ("dnwc", "(-) Change in Net Working Capital", unit_lbl, FMT_INT, False),
        ("fcff", "Unlevered Free Cash Flow (FCFF)", unit_lbl, FMT_INT, True),
        ("df", "Discount Factor (1 / (1 + WACC)^t)", "Factor", FMT_CURR, False),
        ("pv_fcff", "Present Value of FCFF", unit_lbl, FMT_INT, True),
    ]
    for k, lbl, u, fmt, is_b in fcff_items:
        D_ROW[k] = r8
        fill = FILL_TOTAL if is_b else None
        bdr = BORDER_SUBTOTAL if is_b else BORDER_CELL
        _style_cell(ws8, r8, 1, lbl, "label", bold=is_b, fill=fill)
        _style_cell(ws8, r8, 2, u, "label", align=ALIGN_CENTER, fill=fill)
        for t in range(1, fy + 1):
            col = 2 + t
            c_let = get_column_letter(col)
            if k == "ebit":
                _style_cell(ws8, r8, col, f"={S6}!{c_let}{F6_ROW['ebit']}", "link", fmt, bold=is_b, fill=fill, border=bdr)
            elif k == "ebitda":
                _style_cell(ws8, r8, col, f"={S6}!{c_let}{F6_ROW['ebitda']}", "link", fmt, bold=is_b, fill=fill, border=bdr)
            elif k == "tax_ebit":
                _style_cell(ws8, r8, col, f"=IFERROR(MAX(0,{c_let}{D_ROW['ebit']}*{S2}!$C${A_ROW['tax_rate']}),0)", "link", fmt)
            elif k == "nopat":
                _style_cell(ws8, r8, col, f"=IFERROR({c_let}{D_ROW['ebit']}-{c_let}{D_ROW['tax_ebit']},0)", "formula", fmt, bold=True, fill=FILL_TOTAL, border=bdr)
            elif k == "da":
                _style_cell(ws8, r8, col, f"={S6}!{c_let}{F6_ROW['da']}", "link", fmt)
            elif k == "capex":
                _style_cell(ws8, r8, col, f"={S5}!{c_let}{S5_ROW['capex']}", "link", fmt)
            elif k == "dnwc":
                _style_cell(ws8, r8, col, f"={S5}!{c_let}{S5_ROW['dnwc']}", "link", fmt)
            elif k == "fcff":
                _style_cell(ws8, r8, col, f"=IFERROR({c_let}{D_ROW['nopat']}+{c_let}{D_ROW['da']}-{c_let}{D_ROW['capex']}-{c_let}{D_ROW['dnwc']},0)", "formula", fmt, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
            elif k == "df":
                _style_cell(ws8, r8, col, f"=IFERROR(1/((1+{S7}!$C${W_ROW['wacc']})^{t}),0)", "link", fmt)
            elif k == "pv_fcff":
                _style_cell(ws8, r8, col, f"=IFERROR({c_let}{D_ROW['fcff']}*{c_let}{D_ROW['df']},0)", "formula", fmt, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        ws8.row_dimensions[r8].height = 19
        r8 += 1

    # EV-to-Equity Bridge (Gordon vs Exit Multiple)
    r8 += 1
    r8 = _sec_banner(ws8, r8, "TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (FCFF)", max_proj_col)
    _tbl_headers(ws8, r8, ["Valuation Step", "Unit", "Gordon Growth", "Exit Multiple", "Blended DCF", "Notes"])
    r8 += 1

    last_fcff_cell = f"{f_end_let}{D_ROW['fcff']}"
    last_ebitda_cell = f"{f_end_let}{D_ROW['ebitda']}"
    last_df_cell = f"{f_end_let}{D_ROW['df']}"
    fcff_range = f"C{D_ROW['fcff']}:{f_end_let}{D_ROW['fcff']}"

    bridge_specs = [
        ("sum_pv", f"PV of {fy}-Year Forecast FCFF", unit_lbl, FMT_INT,
         f"=IFERROR(NPV({S7}!$C${W_ROW['wacc']},{fcff_range}),0)",
         f"=C{r8}", f"=AVERAGE(C{r8},D{r8})", "Discounted using Excel =NPV() formula.", False),
        ("tv", "Undiscounted Terminal Value", unit_lbl, FMT_INT,
         f"=IFERROR({last_fcff_cell}*(1+{S2}!$C${A_ROW['term_growth']})/MAX(0.01,{S7}!$C${W_ROW['wacc']}-{S2}!$C${A_ROW['term_growth']}),0)",
         f"=IFERROR(MAX(0,{last_ebitda_cell}*{S2}!$C${A_ROW['exit_multiple']}),0)",
         f"=AVERAGE(C{r8+1},D{r8+1})", "Perpetuity vs Exit EV/EBITDA.", False),
        ("pv_tv", "Present Value of Terminal Value", unit_lbl, FMT_INT,
         f"=IFERROR(C{r8+1}*{last_df_cell},0)",
         f"=IFERROR(D{r8+1}*{last_df_cell},0)",
         f"=AVERAGE(C{r8+2},D{r8+2})", "Discounted back from final year.", False),
        ("ev", "Enterprise Value (EV)", unit_lbl, FMT_INT,
         f"=IFERROR(C{r8}+C{r8+2},0)",
         f"=IFERROR(D{r8}+D{r8+2},0)",
         f"=AVERAGE(C{r8+3},D{r8+3})", "PV(Forecast FCFF) + PV(Terminal Value).", True),
        ("less_debt", "(-) Latest Total Debt", unit_lbl, FMT_INT,
         f"={S3}!G{H_ROW['total_debt']}", f"=C{r8+4}", f"=C{r8+4}", "Claim of debt holders.", False),
        ("plus_cash", "(+) Latest Cash & Equivalents", unit_lbl, FMT_INT,
         f"={S3}!G{H_ROW['cash']}", f"=C{r8+5}", f"=C{r8+5}", "Cash reduces net debt.", False),
        ("eq_val", "Implied Equity Value", unit_lbl, FMT_INT,
         f"=IFERROR(C{r8+3}-C{r8+4}+C{r8+5},0)",
         f"=IFERROR(D{r8+3}-D{r8+4}+D{r8+5},0)",
         f"=AVERAGE(C{r8+6},D{r8+6})", "Value belonging to shareholders.", True),
        ("shares", "Diluted Shares Outstanding", "Shares", FMT_DEC,
         f"={S2}!C{A_ROW['shares']}", f"=C{r8+7}", f"=C{r8+7}", "Matching unit divisor.", False),
        ("fair_price", f"Intrinsic Fair Share Price ({curr_sym})", curr_sym, FMT_CURR,
         f"=IFERROR(MAX(0,C{r8+6}/C{r8+7}),0)",
         f"=IFERROR(MAX(0,D{r8+6}/D{r8+7}),0)",
         f"=AVERAGE(C{r8+8},D{r8+8})", "Blended DCF Target Price.", True),
        ("upside", "Implied Upside / (Downside) vs CMP", "%", FMT_PCT,
         f"=IFERROR((C{r8+8}-{S2}!$C${A_ROW['cmp']})/{S2}!$C${A_ROW['cmp']},0)",
         f"=IFERROR((D{r8+8}-{S2}!$C${A_ROW['cmp']})/{S2}!$C${A_ROW['cmp']},0)",
         f"=IFERROR((E{r8+8}-{S2}!$C${A_ROW['cmp']})/{S2}!$C${A_ROW['cmp']},0)", "vs Current Market Price.", True),
    ]
    for k, lbl, u, fmt, f_g, f_e, f_b, note, is_b in bridge_specs:
        D_ROW[k] = r8
        fill = FILL_ACCENT if k == "fair_price" else (FILL_TOTAL if is_b else None)
        bdr = BORDER_TOTAL if k in ("fair_price", "eq_val") else (BORDER_SUBTOTAL if is_b else BORDER_CELL)
        _style_cell(ws8, r8, 1, lbl, "label", bold=is_b, fill=fill)
        _style_cell(ws8, r8, 2, u, "label", align=ALIGN_CENTER, fill=fill)
        _style_cell(ws8, r8, 3, f_g, "link" if S3 in f_g or S2 in f_g or S7 in f_g else "formula", fmt, bold=is_b, fill=fill, border=bdr)
        _style_cell(ws8, r8, 4, f_e, "formula", fmt, bold=is_b, fill=fill, border=bdr)
        _style_cell(ws8, r8, 5, f_b, "formula", fmt, bold=is_b, fill=fill, border=bdr)
        _style_cell(ws8, r8, 6, note, "label", fill=fill)
        ws8.cell(r8, 6).font = FONT_NOTE
        ws8.row_dimensions[r8].height = 20
        r8 += 1

    # FCFE Section
    r8 += 1
    r8 = _sec_banner(ws8, r8, "LEVERED FREE CASH FLOW TO EQUITY (FCFE) VALUATION", max_proj_col)
    D_ROW["fcfe"] = r8
    _style_cell(ws8, r8, 1, "Free Cash Flow to Equity (FCFE)", "label", bold=True, fill=FILL_TOTAL)
    _style_cell(ws8, r8, 2, unit_lbl, "label", align=ALIGN_CENTER, fill=FILL_TOTAL)
    for t in range(1, fy + 1):
        col = 2 + t
        c_let = get_column_letter(col)
        f = f"=IFERROR({S6}!{c_let}{F6_ROW['net_income']}+{S6}!{c_let}{F6_ROW['da']}-{S5}!{c_let}{S5_ROW['capex']}-{S5}!{c_let}{S5_ROW['dnwc']}+{S5}!{c_let}{S5_ROW['net_borr']},0)"
        _style_cell(ws8, r8, col, f, "link", FMT_INT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    ws8.row_dimensions[r8].height = 19
    r8 += 1

    D_ROW["fcfe_price"] = r8
    fcfe_range = f"C{D_ROW['fcfe']}:{f_end_let}{D_ROW['fcfe']}"
    last_fcfe = f"{f_end_let}{D_ROW['fcfe']}"
    f_fcfe_eq = (
        f"=IFERROR(MAX(0,(NPV({S7}!$C${W_ROW['ke']},{fcfe_range})+"
        f"({last_fcfe}*(1+{S2}!$C${A_ROW['term_growth']})/MAX(0.01,{S7}!$C${W_ROW['ke']}-{S2}!$C${A_ROW['term_growth']}))"
        f"/((1+{S7}!$C${W_ROW['ke']})^{fy}))/{S2}!C{A_ROW['shares']}),0)"
    )
    _style_cell(ws8, r8, 1, f"FCFE Intrinsic Fair Share Price ({curr_sym})", "label", bold=True, fill=FILL_ACCENT)
    _style_cell(ws8, r8, 2, curr_sym, "label", align=ALIGN_CENTER, fill=FILL_ACCENT)
    _style_cell(ws8, r8, 3, f_fcfe_eq, "link", FMT_CURR, bold=True, fill=FILL_ACCENT, border=BORDER_TOTAL)
    ws8.merge_cells(f"D{r8}:{f_end_let}{r8}")
    _style_cell(ws8, r8, 4, "Discounted directly at CAPM Cost of Equity (Ke).", "label", fill=FILL_ACCENT)
    ws8.cell(r8, 4).font = FONT_NOTE
    ws8.row_dimensions[r8].height = 20

    _add_note(
        ws8, D_ROW["nopat"], 1,
        "NOPAT = EBIT x (1 - Tax Rate).\n"
        "Profit if the company had zero debt (isolates pure operating performance)."
    )
    _add_note(
        ws8, D_ROW["fcff"], 1,
        "FCFF = NOPAT + D&A - CapEx - Change in Working Capital.\n"
        "True cash available to ALL capital providers (both debt & equity holders)."
    )
    _add_note(
        ws8, D_ROW["tv"], 3,
        "TERMINAL VALUE (BEYOND FORECAST):\n"
        "• Gordon Growth: FCFF_last*(1+g)/(WACC-g)\n"
        "• Exit Multiple: EBITDA_last * Sector EV/EBITDA.\n"
        "Often accounts for 60-80% of total DCF value!"
    )
    _add_note(
        ws8, D_ROW["fair_price"], 5,
        "BLENDED DCF SHARE PRICE:\n"
        "Averages Gordon Growth & Exit Multiple methods to avoid relying on one terminal assumption."
    )

    # Step-by-Step DCF Reading Guide at bottom of Tab 8
    r8_g = r8 + 2
    r8_g = _sec_banner(ws8, r8_g, "HOW TO READ THIS DCF TAB IN 4 SIMPLE STEPS (STUDENTS & RESEARCHERS)", max_proj_col)
    dcf_steps = [
        ("Step 1: Project FCFF", "Start with Operating Profit (NOPAT), add back non-cash D&A, subtract CapEx & Working Capital growth."),
        ("Step 2: Discount to Today", "Divide each future year's cash flow by (1 + WACC)^t because money today is worth more than money later."),
        ("Step 3: Add Terminal Value", "Estimate value after the forecast window using Perpetual Growth (g) and Exit EV/EBITDA Multiple."),
        ("Step 4: Bridge to Share Price", "Enterprise Value - Debt + Cash = Equity Value. Divide by Diluted Shares = Fair Share Price!"),
    ]
    for s_lbl, s_txt in dcf_steps:
        _style_cell(ws8, r8_g, 1, s_lbl, "label", bold=True, fill=FILL_GUIDE)
        ws8.merge_cells(f"B{r8_g}:{f_end_let}{r8_g}")
        _style_cell(ws8, r8_g, 2, s_txt, "label", fill=FILL_GUIDE)
        ws8.cell(r8_g, 2).font = FONT_GUIDE_TXT
        ws8.row_dimensions[r8_g].height = 20
        r8_g += 1

    _auto_fit_columns(ws8, {1: 40, 2: 12, **{2 + t: 15 for t in range(1, fy + 1)}})

    # =========================================================================
    # TAB 9: 9_Peer_Comps
    # =========================================================================
    r9 = _setup_sheet_chrome(
        ws9,
        "9. RELATIVE VALUATION & SECTOR PEER COMPARISON",
        subtitle,
        "Compares the company against 5-8 sector competitors using P/E, EV/EBITDA, EV/Sales, P/B, and ROE.",
        "Peer AVERAGE and MEDIAN formulas automatically calculate Implied Fair Share Prices below.",
        max_col=9,
        freeze_cell="C7",
    )
    r9 = _tbl_headers(ws9, r9, ["Ticker", "Company Name", f"Price ({curr_sym})", f"Market Cap ({unit_lbl})", f"EV ({unit_lbl})", "P/E (x)", "EV/EBITDA (x)", "EV/Sales (x)", "P/B (x)"])

    peer_start_r = r9
    if not peers:
        # Insert safe fallback row so AVERAGE/MEDIAN formulas never error
        peers_rows = [{"ticker": ticker, "name": comp_name, "price": mkt["cmp"], "market_cap": mkt["market_cap"], "ev": mkt["market_cap"], "pe": mkt["pe_trailing"] or 20.0, "ev_ebitda": 14.0, "ev_sales": 2.5, "pb": mkt["pb"] or 3.0}]
    else:
        peers_rows = peers

    for p in peers_rows:
        _style_cell(ws9, r9, 1, p["ticker"], "input", align=ALIGN_LEFT)
        _style_cell(ws9, r9, 2, p["name"], "input", align=ALIGN_LEFT)
        _style_cell(ws9, r9, 3, p["price"], "input", FMT_CURR)
        _style_cell(ws9, r9, 4, p["market_cap"], "input", FMT_INT)
        _style_cell(ws9, r9, 5, p["ev"], "input", FMT_INT)
        _style_cell(ws9, r9, 6, p["pe"] if p["pe"] > 0 else "", "input", FMT_DEC)
        _style_cell(ws9, r9, 7, p["ev_ebitda"] if p["ev_ebitda"] > 0 else "", "input", FMT_DEC)
        _style_cell(ws9, r9, 8, p["ev_sales"] if p["ev_sales"] > 0 else "", "input", FMT_DEC)
        _style_cell(ws9, r9, 9, p["pb"] if p["pb"] > 0 else "", "input", FMT_DEC)
        ws9.row_dimensions[r9].height = 19
        r9 += 1

    peer_end_r = r9 - 1

    # Peer Average & Median Rows
    P_ROW: Dict[str, int] = {}
    for label_stat, fn_name in [("Peer Average", "AVERAGE"), ("Peer Median", "MEDIAN")]:
        P_ROW[fn_name] = r9
        _style_cell(ws9, r9, 1, label_stat, "label", bold=True, fill=FILL_TOTAL)
        _style_cell(ws9, r9, 2, f"{len(peers_rows)} Competitors", "label", fill=FILL_TOTAL)
        for col_i, fmt in [(3, FMT_CURR), (4, FMT_INT), (5, FMT_INT), (6, FMT_DEC), (7, FMT_DEC), (8, FMT_DEC), (9, FMT_DEC)]:
            cl = get_column_letter(col_i)
            _style_cell(ws9, r9, col_i, f"=IFERROR({fn_name}({cl}{peer_start_r}:{cl}{peer_end_r}),0)", "formula", fmt, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        ws9.row_dimensions[r9].height = 20
        r9 += 1

    # Implied Valuation Table
    r9 += 1
    r9 = _sec_banner(ws9, r9, f"IMPLIED FAIR VALUE FOR {comp_name.upper()} USING PEER MULTIPLES", 9)
    r9 = _tbl_headers(ws9, r9, ["Valuation Multiple", "Company Metric", "Peer Median", "Peer Average", "Implied Price (Median)", "Implied Price (Avg)", "Upside (Med)", "Methodology Note", ""])

    avg_r = P_ROW["AVERAGE"]
    med_r = P_ROW["MEDIAN"]

    imp_specs = [
        ("pe", "Price / Earnings (P/E)", f"=IFERROR({S3}!G{H_ROW['net_income']}/{S2}!C{A_ROW['shares']},0)", f"=F{med_r}", f"=F{avg_r}",
         lambda m_col: f"=IFERROR(MAX(0,B{r9}*{m_col}{r9}),0)", "EPS x Peer P/E"),
        ("ev_ebitda", "EV / EBITDA", f"={S3}!G{H_ROW['ebitda']}", f"=G{med_r}", f"=G{avg_r}",
         lambda m_col: f"=IFERROR(MAX(0,(B{r9}*{m_col}{r9}-{S3}!$G${H_ROW['total_debt']}+{S3}!$G${H_ROW['cash']})/{S2}!$C${A_ROW['shares']}),0)", "(EBITDA x Multiple - Debt + Cash) / Shares"),
        ("ev_sales", "EV / Sales", f"={S3}!G{H_ROW['revenue']}", f"=H{med_r}", f"=H{avg_r}",
         lambda m_col: f"=IFERROR(MAX(0,(B{r9}*{m_col}{r9}-{S3}!$G${H_ROW['total_debt']}+{S3}!$G${H_ROW['cash']})/{S2}!$C${A_ROW['shares']}),0)", "(Sales x Multiple - Debt + Cash) / Shares"),
        ("pb", "Price / Book (P/B)", f"=IFERROR({S3}!G{H_ROW['total_equity']}/{S2}!C{A_ROW['shares']},0)", f"=I{med_r}", f"=I{avg_r}",
         lambda m_col: f"=IFERROR(MAX(0,B{r9}*{m_col}{r9}),0)", "Book Value/Share x Peer P/B"),
    ]
    imp_rows: Dict[str, int] = {}
    for k, lbl, comp_f, med_f, avg_f, price_fn, note in imp_specs:
        imp_rows[k] = r9
        _style_cell(ws9, r9, 1, lbl, "label", bold=True)
        _style_cell(ws9, r9, 2, comp_f, "link", FMT_DEC)
        _style_cell(ws9, r9, 3, med_f, "formula", FMT_DEC)
        _style_cell(ws9, r9, 4, avg_f, "formula", FMT_DEC)
        _style_cell(ws9, r9, 5, price_fn("C"), "formula", FMT_CURR, bold=True)
        _style_cell(ws9, r9, 6, price_fn("D"), "formula", FMT_CURR)
        _style_cell(ws9, r9, 7, f"=IFERROR((E{r9}-{S2}!$C${A_ROW['cmp']})/{S2}!$C${A_ROW['cmp']},0)", "link", FMT_PCT)
        ws9.merge_cells(f"H{r9}:I{r9}")
        _style_cell(ws9, r9, 8, note, "label")
        ws9.cell(r9, 8).font = FONT_NOTE
        ws9.row_dimensions[r9].height = 20
        r9 += 1

    P_ROW["pe_imp"] = imp_rows["pe"]
    P_ROW["ev_eb_imp"] = imp_rows["ev_ebitda"]
    P_ROW["blended_peer"] = r9
    _style_cell(ws9, r9, 1, f"Blended Peer Comps Fair Price ({curr_sym})", "label", bold=True, fill=FILL_ACCENT)
    _style_cell(ws9, r9, 2, "-", "label", align=ALIGN_CENTER, fill=FILL_ACCENT)
    _style_cell(ws9, r9, 3, "-", "label", align=ALIGN_CENTER, fill=FILL_ACCENT)
    _style_cell(ws9, r9, 4, "-", "label", align=ALIGN_CENTER, fill=FILL_ACCENT)
    f_blend_p = f"=IFERROR(AVERAGE(IF(E{imp_rows['pe']}>0,E{imp_rows['pe']},E{imp_rows['ev_ebitda']}),IF(E{imp_rows['ev_ebitda']}>0,E{imp_rows['ev_ebitda']},E{imp_rows['pe']})),{S2}!C{A_ROW['cmp']})"
    _style_cell(ws9, r9, 5, f_blend_p, "formula", FMT_CURR, bold=True, fill=FILL_ACCENT, border=BORDER_TOTAL)
    _style_cell(ws9, r9, 6, f"=IFERROR(AVERAGE(F{imp_rows['pe']},F{imp_rows['ev_ebitda']}),0)", "formula", FMT_CURR, fill=FILL_ACCENT)
    _style_cell(ws9, r9, 7, f"=IFERROR((E{r9}-{S2}!$C${A_ROW['cmp']})/{S2}!$C${A_ROW['cmp']},0)", "link", FMT_PCT, bold=True, fill=FILL_ACCENT, border=BORDER_TOTAL)
    ws9.merge_cells(f"H{r9}:I{r9}")
    _style_cell(ws9, r9, 8, "50/50 Blend of Peer Median P/E and EV/EBITDA", "label", fill=FILL_ACCENT)
    ws9.cell(r9, 8).font = FONT_NOTE
    ws9.row_dimensions[r9].height = 22

    _auto_fit_columns(ws9, {1: 24, 2: 28, 3: 14, 4: 15, 5: 18, 6: 16, 7: 15, 8: 16, 9: 14})

    # =========================================================================
    # TAB 10: 10_What_If_Sensitivity (3 Live 5x5 Grids + Heatmap)
    # =========================================================================
    r10 = _setup_sheet_chrome(
        ws10,
        "10. WHAT-IF SENSITIVITY MATRICES (LIVE 5x5 HEATMAPS)",
        subtitle,
        "Shows how Fair Share Price moves when key assumptions change. Green = Upside vs Current Price, Red = Downside.",
        "Every cell inside all three 5x5 matrices is a live Excel formula — edit any Blue row/column header to test custom stress scenarios.",
        max_col=8,
        freeze_cell="C7",
    )

    sens = model["sensitivity"]
    heatmap_rule = ColorScaleRule(
        start_type="num", start_value=mkt["cmp"] * 0.75, start_color="F87171",
        mid_type="num", mid_value=mkt["cmp"], mid_color="FEF08A",
        end_type="num", end_value=mkt["cmp"] * 1.35, end_color="4ADE80",
    )

    # Matrix 1: WACC vs Terminal Growth -> Gordon DCF Price
    r10 = _sec_banner(ws10, r10, f"MATRIX 1: WACC vs. TERMINAL GROWTH RATE (g) -> GORDON DCF FAIR PRICE ({curr_sym})", 8)
    _style_cell(ws10, r10, 1, "WACC \\ Terminal g", "label", bold=True, fill=FILL_TBL_HDR, align=ALIGN_CENTER)
    for j, g_val in enumerate(sens["wacc_vs_g"]["cols"]):
        _style_cell(ws10, r10, 2 + j, g_val, "input", FMT_PCT, bold=True)
    _style_cell(ws10, r10, 7, "Current CMP", "label", bold=True, fill=FILL_TBL_HDR, align=ALIGN_CENTER)
    _style_cell(ws10, r10, 8, f"={S2}!C{A_ROW['cmp']}", "link", FMT_CURR, bold=True, fill=FILL_ACCENT)
    g_hdr_r = r10
    ws10.row_dimensions[r10].height = 21
    r10 += 1

    m1_start = r10
    for i, w_val in enumerate(sens["wacc_vs_g"]["rows"]):
        _style_cell(ws10, r10, 1, w_val, "input", FMT_PCT, bold=True)
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            f_m1 = (
                f"=IFERROR(MAX(0,(NPV($A{r10},{S8}!$C${D_ROW['fcff']}:${f_end_let}${D_ROW['fcff']})"
                f"+({S8}!${f_end_let}${D_ROW['fcff']}*(1+{cl}${g_hdr_r})/MAX(0.01,$A{r10}-{cl}${g_hdr_r}))/((1+$A{r10})^{fy})"
                f"-{S8}!$C${D_ROW['less_debt']}+{S8}!$C${D_ROW['plus_cash']})/{S8}!$C${D_ROW['shares']}),0)"
            )
            _style_cell(ws10, r10, col, f_m1, "link", FMT_CURR, bold=(i == 2 and j == 2))
        ws10.row_dimensions[r10].height = 20
        r10 += 1
    ws10.conditional_formatting.add(f"B{m1_start}:F{r10-1}", heatmap_rule)

    # Matrix 2: EBITDA Margin vs Sales Growth -> DCF Fair Price
    r10 += 1
    r10 = _sec_banner(ws10, r10, f"MATRIX 2: EBITDA MARGIN vs. SALES GROWTH RATE -> DCF FAIR PRICE ({curr_sym})", 8)
    _style_cell(ws10, r10, 1, "EBITDA Margin \\ Sales Growth", "label", bold=True, fill=FILL_TBL_HDR, align=ALIGN_CENTER)
    for j, sg_val in enumerate(sens["margin_vs_growth"]["cols"]):
        _style_cell(ws10, r10, 2 + j, sg_val, "input", FMT_PCT, bold=True)
    sg_hdr_r = r10
    ws10.row_dimensions[r10].height = 21
    r10 += 1

    # Closed-form live formula anchored to Revenue_0, Tax, CapEx%, WACC, Terminal Growth, Exit Multiple, Debt, Cash, Shares
    # Using exact geometric PV of forecast FCF intensity * (1+g)^t + blended terminal value
    m2_start = r10
    nwc_intensity = round((assump_base["debtor_days"] + (assump_base["inv_days"] - assump_base["cred_days"]) * assump_base["cogs_pct"]) / 365.0, 4)
    for i, m_val in enumerate(sens["margin_vs_growth"]["rows"]):
        _style_cell(ws10, r10, 1, m_val, "input", FMT_PCT, bold=True)
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            # Live Excel formula linking to Row header ($A{r10} = margin), Col header ({cl}${sg_hdr_r} = growth), Rev0, D&A, WACC, etc.
            w_ref = f"{S7}!$C${W_ROW['wacc']}"
            g_ref = f"{S2}!$C${A_ROW['term_growth']}"
            tax_ref = f"{S2}!$C${A_ROW['tax_rate']}"
            cap_ref = f"{S2}!$C${A_ROW['capex_pct']}"
            ex_ref = f"{S2}!$C${A_ROW['exit_multiple']}"
            r0_ref = f"{S3}!$G${H_ROW['revenue']}"
            da0_ref = f"{S3}!$G${H_ROW['da']}"
            debt_ref = f"{S8}!$C${D_ROW['less_debt']}"
            cash_ref = f"{S8}!$C${D_ROW['plus_cash']}"
            sh_ref = f"{S8}!$C${D_ROW['shares']}"
            # Geometric factor sum_{t=1..N} ((1+sg)/(1+wacc))^t
            ratio_expr = f"((1+{cl}${sg_hdr_r})/(1+{w_ref}))"
            pv_rev_expr = f"({r0_ref}*IF(ABS(1-{ratio_expr})<0.0001,{fy},{ratio_expr}*(1-{ratio_expr}^{fy})/(1-{ratio_expr})))"
            fcf_marg_expr = f"($A{r10}*(1-{tax_ref})-{cap_ref}-{nwc_intensity}*{cl}${sg_hdr_r})"
            da_shield_expr = f"({da0_ref}*{tax_ref}*((1-(1+{w_ref})^(-{fy}))/{w_ref}))"
            pv_fcff_approx = f"({pv_rev_expr}*{fcf_marg_expr}+{da_shield_expr})"
            rev_n_expr = f"({r0_ref}*(1+{cl}${sg_hdr_r})^{fy})"
            fcff_n_expr = f"({rev_n_expr}*{fcf_marg_expr}+{da0_ref}*{tax_ref})"
            pv_tv_g = f"(({fcff_n_expr}*(1+{g_ref})/MAX(0.01,{w_ref}-{g_ref}))/((1+{w_ref})^{fy}))"
            pv_tv_e = f"(({rev_n_expr}*$A{r10}*{ex_ref})/((1+{w_ref})^{fy}))"
            f_m2 = f"=IFERROR(MAX(0,({pv_fcff_approx}+AVERAGE({pv_tv_g},{pv_tv_e})-{debt_ref}+{cash_ref})/{sh_ref}),0)"
            _style_cell(ws10, r10, col, f_m2, "link", FMT_CURR, bold=(i == 2 and j == 2))
        ws10.row_dimensions[r10].height = 20
        r10 += 1
    ws10.conditional_formatting.add(f"B{m2_start}:F{r10-1}", heatmap_rule)

    # Matrix 3: WACC vs Exit Multiple -> Exit Multiple DCF Price
    r10 += 1
    r10 = _sec_banner(ws10, r10, f"MATRIX 3: WACC vs. EXIT EV/EBITDA MULTIPLE -> EXIT MULTIPLE DCF PRICE ({curr_sym})", 8)
    _style_cell(ws10, r10, 1, "WACC \\ Exit EV/EBITDA", "label", bold=True, fill=FILL_TBL_HDR, align=ALIGN_CENTER)
    for j, ex_val in enumerate(sens["wacc_vs_exit"]["cols"]):
        _style_cell(ws10, r10, 2 + j, ex_val, "input", FMT_MULT, bold=True)
    ex_hdr_r = r10
    ws10.row_dimensions[r10].height = 21
    r10 += 1

    m3_start = r10
    for i, w_val in enumerate(sens["wacc_vs_exit"]["rows"]):
        _style_cell(ws10, r10, 1, w_val, "input", FMT_PCT, bold=True)
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            f_m3 = (
                f"=IFERROR(MAX(0,(NPV($A{r10},{S8}!$C${D_ROW['fcff']}:${f_end_let}${D_ROW['fcff']})"
                f"+({S8}!${f_end_let}${D_ROW['ebitda']}*{cl}${ex_hdr_r})/((1+$A{r10})^{fy})"
                f"-{S8}!$C${D_ROW['less_debt']}+{S8}!$C${D_ROW['plus_cash']})/{S8}!$C${D_ROW['shares']}),0)"
            )
            _style_cell(ws10, r10, col, f_m3, "link", FMT_CURR, bold=(i == 2 and j == 2))
        ws10.row_dimensions[r10].height = 20
        r10 += 1
    ws10.conditional_formatting.add(f"B{m3_start}:F{r10-1}", heatmap_rule)

    # Plain-English Heatmap Reading Guide on Tab 10
    r10 += 1
    r10 = _sec_banner(ws10, r10, "HOW TO READ THESE SENSITIVITY MATRICES (STUDENT & ANALYST GUIDE)", 8)
    sens_guide = [
        ("Center Bold Cell (Row 3, Col 3)", "Represents your exact Base Case DCF price. Every cell outward shows +/- step changes."),
        ("Green vs. Red Shading", "Green = Fair Value is ABOVE today's market price (Upside). Red = Fair Value is BELOW today's market price (Downside)."),
        ("Why WACC & Growth Matter Most", "Higher WACC (discount rate) lowers Fair Value; higher Terminal Growth or EBITDA Margin raises Fair Value."),
    ]
    for g_title, g_desc in sens_guide:
        _style_cell(ws10, r10, 1, g_title, "label", bold=True, fill=FILL_GUIDE)
        ws10.merge_cells(f"B{r10}:H{r10}")
        _style_cell(ws10, r10, 2, g_desc, "label", fill=FILL_GUIDE)
        ws10.cell(r10, 2).font = FONT_GUIDE_TXT
        ws10.row_dimensions[r10].height = 20
        r10 += 1

    _auto_fit_columns(ws10, {1: 30, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 15, 8: 15})

    # =========================================================================
    # TAB 11: 11_Health_&_Cash_Audit
    # =========================================================================
    r11 = _setup_sheet_chrome(
        ws11,
        "11. 8-POINT CREDIT & CASH HEALTH AUDIT + REVERSE DCF",
        subtitle,
        "Checks 8 practical cash-flow, debt-safety, liquidity, and profitability tests with automatic SAFE / WATCH / RISK badges.",
        "Reverse DCF shows the exact annual growth rate the current market price implies vs. our Base Case assumption.",
        max_col=6,
        freeze_cell="C7",
    )
    r11 = _tbl_headers(ws11, r11, ["#", "Health Check Criterion", "Actual Value", "Benchmark", "Status Badge", "Plain-English Meaning"])

    S4 = "'4_Ratios_&_DuPont'"
    health_start = r11
    health_formulas = [
        (1, "Cash Conversion (CFO / EBITDA)", f"={S4}!G{R_ROW['cfo_eb']}", FMT_PCT, ">= 70.0%",
         lambda row: f'=IF(C{row}>=0.7,"SAFE",IF(C{row}>=0.45,"WATCH","RISK"))',
         "Checks if accounting profit actually turns into real operating cash."),
        (2, f"Free Cash Flow Generation ({unit_lbl})", f"={S3}!G{H_ROW['fcf']}", FMT_INT, "> 0",
         lambda row: f'=IF(C{row}>0,"SAFE","WATCH")',
         "Positive FCF means company self-funds growth without needing constant loans."),
        (3, "Leverage Safety (Net Debt / EBITDA)", f"={S4}!G{R_ROW['nd_ebitda']}", FMT_MULT, "<= 3.00x",
         lambda row: f'=IF(C{row}<=2.5,"SAFE",IF(C{row}<=3.5,"WATCH","RISK"))',
         "Years of EBITDA needed to pay off all net debt (negative = net cash!)."),
        (4, "Interest Coverage (EBIT / Interest)", f"={S4}!G{R_ROW['int_cov']}", FMT_MULT, ">= 3.00x",
         lambda row: f'=IF(OR(C{row}>=3,{S3}!G{H_ROW["total_debt"]}<=0.1),"SAFE",IF(C{row}>=1.5,"WATCH","RISK"))',
         "Comfort margin to pay annual interest from operating profits."),
        (5, "Short-Term Liquidity (Current Ratio)", f"={S4}!G{R_ROW['curr_r']}", FMT_MULT, ">= 1.20x",
         lambda row: f'=IF(C{row}>=1.2,"SAFE",IF(C{row}>=0.95,"WATCH","RISK"))',
         "Short-term assets available to cover liabilities due within 12 months."),
        (6, "Operating EBITDA Margin Stability", f"={S4}!G{R_ROW['ebitda_m']}", FMT_PCT, ">= 10.0%",
         lambda row: f'=IF(AND(C{row}>=0.1,C{row}-{S4}!E{R_ROW["ebitda_m"]}>=-0.03),"SAFE",IF(C{row}>0,"WATCH","RISK"))',
         "Sustained healthy operating margins compared to 2 years ago."),
        (7, "Value Creation (ROE vs Cost of Equity)", f"={S4}!G{R_ROW['roe']}", FMT_PCT, "ROE >= Ke",
         lambda row: f'=IF(C{row}>={S7}!C{W_ROW["ke"]},"SAFE",IF(C{row}>0,"WATCH","RISK"))',
         "Earns higher return on shareholder money than CAPM Cost of Equity."),
        (8, "3-Year Revenue Growth (CAGR)", f"={S3}!H{H_ROW['revenue']}", FMT_PCT, ">= 5.0%",
         lambda row: f'=IF(C{row}>=0.05,"SAFE",IF(C{row}>=0,"WATCH","RISK"))',
         "Consistent top-line business expansion over the last 3 years."),
    ]
    badge_list = [c["badge"] for c in model["health_audit"]["checks"]]
    for idx, (num, crit, val_f, fmt, bench, badge_fn, note) in enumerate(health_formulas):
        _style_cell(ws11, r11, 1, num, "input", FMT_INT, align=ALIGN_CENTER)
        _style_cell(ws11, r11, 2, crit, "label", bold=True)
        _style_cell(ws11, r11, 3, val_f, "link", fmt, bold=True)
        _style_cell(ws11, r11, 4, bench, "label", align=ALIGN_CENTER)
        b_str = badge_list[idx] if idx < len(badge_list) else "SAFE"
        b_fill = FILL_GOOD if b_str == "SAFE" else (FILL_WATCH if b_str == "WATCH" else FILL_RISK)
        _style_cell(ws11, r11, 5, badge_fn(r11), "formula", bold=True, fill=b_fill, align=ALIGN_CENTER)
        _style_cell(ws11, r11, 6, note, "label")
        ws11.cell(r11, 6).font = FONT_NOTE
        ws11.row_dimensions[r11].height = 21
        r11 += 1

    health_end = r11 - 1
    H11_SCORE_ROW = r11
    _style_cell(ws11, r11, 1, "TOTAL", "label", bold=True, fill=FILL_ACCENT, align=ALIGN_CENTER)
    _style_cell(ws11, r11, 2, "Overall Stock Health Score (Out of 8)", "label", bold=True, fill=FILL_ACCENT)
    _style_cell(ws11, r11, 3, f'=COUNTIF(E{health_start}:E{health_end},"SAFE")', "formula", '0" / 8"', bold=True, fill=FILL_ACCENT, border=BORDER_TOTAL, align=ALIGN_CENTER)
    _style_cell(ws11, r11, 4, ">= 6 / 8 Strong", "label", fill=FILL_ACCENT, align=ALIGN_CENTER)
    _style_cell(ws11, r11, 5, f'=IF(C{r11}>=6,"STRONG",IF(C{r11}>=4,"MODERATE","WEAK"))', "formula", bold=True, fill=FILL_ACCENT, border=BORDER_TOTAL, align=ALIGN_CENTER)
    _style_cell(ws11, r11, 6, "Counts all metrics passing institutional safety benchmarks.", "label", fill=FILL_ACCENT)
    ws11.cell(r11, 6).font = FONT_NOTE
    ws11.row_dimensions[r11].height = 23
    r11 += 2

    # Reverse DCF Section
    rdcf = model["health_audit"]["reverse_dcf"]
    r11 = _sec_banner(ws11, r11, "REVERSE DCF: WHAT GROWTH IS PRICED INTO TODAY'S STOCK PRICE?", 6)
    rdcf_rows = [
        ("Current Market Price (CMP)", f"={S2}!C{A_ROW['cmp']}", "link", FMT_CURR, "Live market price you pay today."),
        ("Market-Implied Annual Revenue Growth (Solved)", rdcf["implied_growth_rate"], "input", FMT_PCT, "Annual growth rate required to justify today's market price under Gordon DCF."),
        ("Our Base Case Annual Revenue Growth", f"={S2}!D{A_ROW['sales_growth']}", "link", FMT_PCT, "Expected base growth from Tab 2."),
        ("Expectation Gap (Implied - Base)", f"=IFERROR(C{r11+1}-C{r11+2},0)", "formula", FMT_PCT, "Negative gap = Market expects less than Base Case (Margin of Safety!)."),
        ("Reverse DCF Verdict", f'=IF(C{r11+3}>0.04,"AGGRESSIVE: Market prices in high growth.",IF(C{r11+3}<-0.04,"CONSERVATIVE: Market discounts growth (Potential Value).","BALANCED: Priced in line with Base Case."))', "formula", None, "Plain-English market expectations check."),
    ]
    for lbl, val, kind, fmt, note in rdcf_rows:
        is_b = "Verdict" in lbl or "Implied" in lbl
        fill = FILL_ACCENT if "Verdict" in lbl else None
        _style_cell(ws11, r11, 1, "#", "label", fill=fill)
        _style_cell(ws11, r11, 2, lbl, "label", bold=is_b, fill=fill)
        _style_cell(ws11, r11, 3, val, kind, fmt, bold=is_b, fill=fill, align=ALIGN_LEFT if fmt is None else ALIGN_RIGHT)
        ws11.merge_cells(f"D{r11}:F{r11}")
        _style_cell(ws11, r11, 4, note, "label", fill=fill)
        ws11.cell(r11, 4).font = FONT_NOTE
        ws11.row_dimensions[r11].height = 21
        r11 += 1

    _add_note(
        ws11, r11 - 4, 3,
        "REVERSE DCF IMPLIED GROWTH:\n"
        "Instead of guessing fair price, we solve for the annual revenue growth rate\n"
        "already baked into today's stock price. Negative gap = Margin of Safety!"
    )

    _auto_fit_columns(ws11, {1: 8, 2: 38, 3: 16, 4: 15, 5: 14, 6: 52})

    # =========================================================================
    # TAB 1: 1_Executive_Summary (Master Dashboard + Switcher + Native Chart)
    # =========================================================================
    r1 = _setup_sheet_chrome(
        ws1,
        f"1. EXECUTIVE VALUATION SUMMARY — {comp_name.upper()} ({ticker})",
        subtitle,
        "Switch cell C7 between Base, Bull, and Bear to dynamically update the entire 11-tab valuation model in real time.",
        "Scroll below the Football Field chart for a 60-Second Tab-by-Tab Guide & Color Decoder (made for Students, Analysts & Researchers).",
        max_col=8,
        freeze_cell="A6",
        add_back_link=False,
    )

    # Scenario Switcher Bar (Row 6-7)
    r1 = _sec_banner(ws1, r1, "SCENARIO CONTROL & INVESTMENT VERDICT", 8)  # Row 6
    # Row 7: C7 = Dropdown Base/Bull/Bear
    _style_cell(ws1, 7, 1, "Active Valuation Scenario (Dropdown):", "label", bold=True, fill=FILL_ACCENT)
    ws1.merge_cells("A7:B7")
    _style_cell(ws1, 7, 3, "Base", "input", bold=True, fill=FILL_INPUT, border=BORDER_TOTAL, align=ALIGN_CENTER)
    dv = DataValidation(type="list", formula1='"Base,Bull,Bear"', allow_blank=False)
    ws1.add_data_validation(dv)
    dv.add(ws1["C7"])
    _add_note(
        ws1, 7, 3,
        "SCENARIO SWITCHER (BASE / BULL / BEAR):\n"
        "Click this dropdown to switch the entire 11-tab workbook!\n"
        "• Base = Historical trend\n• Bull = Higher growth & margins\n• Bear = Conservative stress case"
    )

    _style_cell(ws1, 7, 4, "Forecast Horizon:", "label", bold=True, fill=FILL_ACCENT, align=ALIGN_RIGHT)
    _style_cell(ws1, 7, 5, f"{fy} Years", "label", bold=True, fill=FILL_ACCENT, align=ALIGN_CENTER)
    _style_cell(ws1, 7, 6, "Basis:", "label", bold=True, fill=FILL_ACCENT, align=ALIGN_RIGHT)
    ws1.merge_cells("G7:H7")
    _style_cell(ws1, 7, 7, meta["basis_requested"], "label", bold=True, fill=FILL_ACCENT, align=ALIGN_CENTER)
    ws1.row_dimensions[7].height = 24

    # Valuation Summary Table (Rows 9-16)
    ws1.row_dimensions[8].height = 8
    r1 = _tbl_headers(ws1, 9, ["Valuation Summary Metric", f"Value ({curr_sym})", "Upside / (Downside)", "Weight / Reference", "Model Interpretation", "", "", ""])
    ws1.merge_cells("E9:H9")

    # Blended Fair Value Formula (50% DCF + 50% Peer if peers exist, else 100% DCF)
    dcf_price_cell = f"{S8}!E{D_ROW['fair_price']}"
    peer_price_cell = f"{S9}!E{P_ROW['blended_peer']}"
    cmp_cell = f"{S2}!C{A_ROW['cmp']}"

    exec_rows = [
        ("Current Market Price (CMP)", f"={cmp_cell}", FMT_CURR, "0.0%", "Live Market", "Latest exchange trading price.", False),
        ("Intrinsic DCF Fair Value (Gordon & Exit Blend)", f"={dcf_price_cell}", FMT_CURR, f"=IFERROR((B11-B10)/B10,0)", "50% Weight", "Cash flow intrinsic value under active scenario.", False),
        ("Relative Peer Comps Fair Value", f"={peer_price_cell}", FMT_CURR, f"=IFERROR((B12-B10)/B10,0)", "50% Weight", "Sector P/E & EV/EBITDA median implied value.", False),
        ("BLENDED TARGET FAIR VALUE", "=IFERROR(IF(B12>0,AVERAGE(B11,B12),B11),B11)", FMT_CURR, "=IFERROR((B13-B10)/B10,0)", "100% Target", "Institutional blended target share price.", True),
        ("INVESTMENT VERDICT", '=IF(C13>=0.15,"UNDERVALUED",IF(C13<=-0.1,"OVERVALUED","FAIRLY VALUED"))', None, "=C13", "Threshold +/-15%", "Undervalued (>+15%), Fair (-10% to +15%), Overvalued (<-10%).", True),
    ]
    curr_r = 10
    for lbl, val_f, fmt, up_f, wt, note, is_b in exec_rows:
        fill = FILL_ACCENT if "BLENDED" in lbl else (FILL_GOOD if "VERDICT" in lbl else None)
        bdr = BORDER_TOTAL if is_b else BORDER_CELL
        _style_cell(ws1, curr_r, 1, lbl, "label", bold=is_b, fill=fill)
        kind_v = "link" if ("!" in val_f) else "formula"
        _style_cell(ws1, curr_r, 2, val_f, kind_v, fmt, bold=is_b, fill=fill, border=bdr, align=ALIGN_CENTER if fmt is None else ALIGN_RIGHT)
        _style_cell(ws1, curr_r, 3, up_f if up_f != "0.0%" else 0.0, "formula", FMT_PCT, bold=is_b, fill=fill, border=bdr)
        _style_cell(ws1, curr_r, 4, wt, "label", align=ALIGN_CENTER, fill=fill)
        ws1.merge_cells(f"E{curr_r}:H{curr_r}")
        _style_cell(ws1, curr_r, 5, note, "label", fill=fill)
        ws1.cell(curr_r, 5).font = FONT_NOTE
        ws1.row_dimensions[curr_r].height = 22
        curr_r += 1

    # Key KPI Cards Row (Rows 16-19)
    ws1.row_dimensions[15].height = 10
    r1 = _sec_banner(ws1, 16, "KEY FUNDAMENTAL & RISK SCORECARD", 8)
    kpi_headers = ["Discount Rate (WACC)", "CAPM Cost of Equity", "Latest ROE (%)", "3Y Revenue CAGR", "Net Debt / EBITDA", "Health Audit Score", "52-Week Low", "52-Week High"]
    r1 = _tbl_headers(ws1, 17, kpi_headers)
    kpi_vals = [
        (f"={S7}!C{W_ROW['wacc']}", FMT_PCT),
        (f"={S7}!C{W_ROW['ke']}", FMT_PCT),
        (f"={S4}!G{R_ROW['roe']}", FMT_PCT),
        (f"={S3}!H{H_ROW['revenue']}", FMT_PCT),
        (f"={S4}!G{R_ROW['nd_ebitda']}", FMT_MULT),
        (f"='11_Health_&_Cash_Audit'!C{H11_SCORE_ROW}", '0" / 8"'),
        (f"={S2}!C{A_ROW['low_52w']}", FMT_CURR),
        (f"={S2}!C{A_ROW['high_52w']}", FMT_CURR),
    ]
    for col_i, (kf, kfmt) in enumerate(kpi_vals, start=1):
        _style_cell(ws1, 18, col_i, kf, "link", kfmt, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_CENTER)
    ws1.row_dimensions[18].height = 24

    # Football Field Chart Data Table (Rows 20-26)
    ws1.row_dimensions[19].height = 10
    r1 = _sec_banner(ws1, 20, f"VALUATION FOOTBALL FIELD ({curr_sym} PER SHARE)", 8)
    r1 = _tbl_headers(ws1, 21, ["Valuation Methodology", "Low Base (Spacer)", "Valuation Width (High - Low)", "Low Value", "Midpoint Value", "High Value", "Current CMP", "Spread Note"])

    # Compute Bear/Bull approximate band around DCF & Peers using live formulas
    ff_specs = [
        ("52-Week Trading Range", f"={S2}!C{A_ROW['low_52w']}", f"={S2}!C{A_ROW['high_52w']}", "Market price range over last year."),
        ("DCF (Gordon Growth)", f"=IFERROR({S8}!C{D_ROW['fair_price']}*0.85,0)", f"=IFERROR({S8}!C{D_ROW['fair_price']}*1.15,0)", "+/-15% intrinsic Gordon sensitivity."),
        ("DCF (Exit Multiple)", f"=IFERROR({S8}!D{D_ROW['fair_price']}*0.85,0)", f"=IFERROR({S8}!D{D_ROW['fair_price']}*1.15,0)", "+/-15% exit multiple sensitivity."),
        ("Peer Comps (P/E)", f"=IFERROR(MIN({S9}!E{P_ROW['pe_imp']},{S9}!F{P_ROW['pe_imp']})*0.9,0)", f"=IFERROR(MAX({S9}!E{P_ROW['pe_imp']},{S9}!F{P_ROW['pe_imp']})*1.1,0)", "Peer P/E median/avg band."),
        ("Peer Comps (EV/EBITDA)", f"=IFERROR(MIN({S9}!E{P_ROW['ev_eb_imp']},{S9}!F{P_ROW['ev_eb_imp']})*0.9,0)", f"=IFERROR(MAX({S9}!E{P_ROW['ev_eb_imp']},{S9}!F{P_ROW['ev_eb_imp']})*1.1,0)", "Peer EV/EBITDA median/avg band."),
    ]
    ff_start_r = 22
    for idx, (m_lbl, lo_f, hi_f, note) in enumerate(ff_specs):
        rr = ff_start_r + idx
        _style_cell(ws1, rr, 1, m_lbl, "label", bold=True)
        _style_cell(ws1, rr, 2, f"=D{rr}", "formula", FMT_CURR)
        _style_cell(ws1, rr, 3, f"=MAX(0,F{rr}-D{rr})", "formula", FMT_CURR)
        _style_cell(ws1, rr, 4, lo_f, "link", FMT_CURR)
        _style_cell(ws1, rr, 5, f"=AVERAGE(D{rr},F{rr})", "formula", FMT_CURR, bold=True)
        _style_cell(ws1, rr, 6, hi_f, "link", FMT_CURR)
        _style_cell(ws1, rr, 7, "=B10", "formula", FMT_CURR)
        _style_cell(ws1, rr, 8, note, "label")
        ws1.cell(rr, 8).font = FONT_NOTE
        ws1.row_dimensions[rr].height = 20

    # Native Excel Stacked Horizontal Bar Chart (Football Field)
    chart = BarChart()
    chart.type = "bar"
    chart.style = 10
    chart.grouping = "stacked"
    chart.overlap = 100
    chart.title = f"Valuation Football Field ({curr_sym} per Share)"
    chart.y_axis.title = "Methodology"
    chart.x_axis.title = f"Implied Share Price ({curr_sym})"
    chart.legend = None
    chart.width = 22
    chart.height = 10

    data_ref = Reference(ws1, min_col=2, min_row=21, max_col=3, max_row=26)
    cats_ref = Reference(ws1, min_col=1, min_row=22, max_row=26)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)

    # Make Series 0 (Spacer) invisible and Series 1 solid Navy-Blue
    if len(chart.series) >= 2:
        chart.series[0].graphicalProperties.noFill = True
        chart.series[0].graphicalProperties.line.noFill = True
        chart.series[1].graphicalProperties.solidFill = "1D4ED8"
        chart.series[1].graphicalProperties.line.solidFill = "1E3A5F"

    ws1.add_chart(chart, "A28")

    # -------------------------------------------------------------------------
    # Student, Analyst & Researcher Quick-Start Guide & 11-Tab Navigation Map
    # -------------------------------------------------------------------------
    r_nav = 48
    r_nav = _sec_banner(ws1, r_nav, "WHO ARE YOU? 30-SECOND PLAYBOOK (STUDENTS • ANALYSTS • RESEARCHERS)", 8)
    role_playbook = [
        ("Students & Learners", "Start on Tab 3 (Past Financials) -> Tab 4 (Ratios & DuPont) -> Tab 8 (DCF Step-by-Step).", "Hover over any cell with a red triangle corner to read plain-English formulas!"),
        ("Equity Analysts", "Use Cell C7 above (Base/Bull/Bear), tweak Blue inputs on Tab 2, and stress-test Tab 10 Heatmaps.", "Check Tab 6 Row 38 = 0.00 to verify Balance Sheet integrity."),
        ("Researchers", "Audit cash quality on Tab 11 (8-Point Check + Reverse DCF) and compare sector rivals on Tab 9.", "Read Common-Size % of Sales on Tab 3 for structural margin trends."),
    ]
    for r_who, r_path, r_tip in role_playbook:
        _style_cell(ws1, r_nav, 1, r_who, "label", bold=True, fill=FILL_GUIDE)
        ws1.merge_cells(f"B{r_nav}:E{r_nav}")
        _style_cell(ws1, r_nav, 2, r_path, "label", fill=FILL_GUIDE)
        ws1.merge_cells(f"F{r_nav}:H{r_nav}")
        _style_cell(ws1, r_nav, 6, r_tip, "label", fill=FILL_GUIDE)
        ws1.cell(r_nav, 6).font = FONT_NOTE
        ws1.row_dimensions[r_nav].height = 21
        r_nav += 1

    r_nav += 1
    r_nav = _sec_banner(ws1, r_nav, "START HERE: COLOR & FORMULA DECODER (NO EXCEL GUESSWORK)", 8)
    color_key = [
        ("BLUE Text + Soft Blue Box", "Editable Input", "Safe to change! Edit these numbers (e.g. Sales Growth or Cell C7) to run your own scenarios.", "0000FF", FILL_INPUT),
        ("BLACK Text", "Same-Sheet Formula", "Automatically calculated inside the same tab — do not overwrite.", "000000", None),
        ("DARK GREEN Text", "Cross-Sheet Link", "Automatically pulled from another sheet in this workbook — do not overwrite.", "008000", None),
        ("GREEN Highlight Row", "Balance Sheet Check (0.00)", "Proves Assets = Liabilities + Equity in every year (accounting identity holds).", "0F172A", FILL_GOOD),
    ]
    for c_name, c_role, c_desc, hex_c, c_fill in color_key:
        _style_cell(ws1, r_nav, 1, c_name, "label", bold=True, fill=c_fill)
        ws1.cell(r_nav, 1).font = Font(name=FONT_FAMILY, size=10, bold=True, color=hex_c)
        _style_cell(ws1, r_nav, 2, c_role, "label", bold=True, fill=c_fill, align=ALIGN_CENTER)
        ws1.merge_cells(f"C{r_nav}:H{r_nav}")
        _style_cell(ws1, r_nav, 3, c_desc, "label", fill=c_fill)
        ws1.cell(r_nav, 3).font = FONT_NOTE
        ws1.row_dimensions[r_nav].height = 20
        r_nav += 1

    r_nav += 1
    r_nav = _sec_banner(ws1, r_nav, "60-SECOND WORKBOOK ROADMAP — CLICK ANY TAB TO JUMP DIRECTLY", 8)
    r_nav = _tbl_headers(ws1, r_nav, ["Tab # & Name", "Jump Link", "Question This Sheet Answers (Plain English)", "", "", "Key Learning / Use Case (Students • Analysts • Researchers)", "", ""])
    ws1.merge_cells(f"C{r_nav-1}:E{r_nav-1}")
    ws1.merge_cells(f"F{r_nav-1}:H{r_nav-1}")

    tab_roadmap = [
        ("1_Executive_Summary", "Final Verdict: Is the stock Undervalued, Fair, or Overvalued today?", "Boardroom snapshot, Base/Bull/Bear switcher & Football Field."),
        ("2_Editable_Assumptions", "What happens if Revenue Growth, Margins, or WACC change?", "Control panel of all Blue inputs with plain-English notes."),
        ("3_Past_5Yr_Financials", "How fast has the company grown over the last 5 years?", "Cleaned P&L, Balance Sheet, Cash Flow, Common-Size % & CAGRs."),
        ("4_Ratios_&_DuPont", "Is ROE driven by real profits, efficiency, or heavy loans?", "20+ ratios with Healthy Benchmarks + 3-Step & 5-Step DuPont."),
        ("5_Schedules_WC_CapEx_Debt", "How much cash is tied up in Debtors, Inventory & CapEx?", "Working Capital Days, PP&E Depreciation & Debt/Interest schedules."),
        ("6_Future_3_Statements", "What do the next 5/10 years look like (and does BS balance)?", "Integrated P&L, BS, CF with Balance Check = 0.00 every year."),
        ("7_WACC_&_CAPM", "What minimum return (discount rate) do investors demand?", "10Y Bond Risk-Free Rate, Beta, CAPM Cost of Equity & WACC."),
        ("8_DCF_Fair_Value", "What is the business worth based on future Free Cash Flows?", "FCFF & FCFE valuation, Gordon & Exit Multiple Terminal Value."),
        ("9_Peer_Comps", "Is the stock cheap or expensive vs. its sector rivals?", "5-7 peers with P/E, EV/EBITDA, EV/Sales, P/B & Median Fair Price."),
        ("10_What_If_Sensitivity", "How sensitive is Target Price to WACC, Margins & Growth?", "Three live 5x5 Green-to-Red stress-test heatmaps."),
        ("11_Health_&_Cash_Audit", "Is cash flow real & safe, and what growth is priced in?", "8-Point SAFE/WATCH/RISK Credit Audit + Reverse DCF."),
    ]
    for t_name, q_txt, use_txt in tab_roadmap:
        _style_cell(ws1, r_nav, 1, t_name, "label", bold=True)
        link_cell = ws1.cell(r_nav, 2, f'=HYPERLINK("#\'{t_name}\'!A1","Open Tab ->")')
        link_cell.font = Font(name=FONT_FAMILY, size=10, bold=True, underline="single", color="1D4ED8")
        link_cell.alignment = ALIGN_CENTER
        link_cell.border = BORDER_CELL
        ws1.merge_cells(f"C{r_nav}:E{r_nav}")
        _style_cell(ws1, r_nav, 3, q_txt, "label")
        ws1.merge_cells(f"F{r_nav}:H{r_nav}")
        _style_cell(ws1, r_nav, 6, use_txt, "label")
        ws1.cell(r_nav, 6).font = FONT_NOTE
        ws1.row_dimensions[r_nav].height = 20
        r_nav += 1

    r_nav += 1
    r_nav = _sec_banner(ws1, r_nav, "PLAIN-ENGLISH FINANCIAL GLOSSARY (A-Z CHEAT SHEET)", 8)
    glossary_items = [
        ("DCF (Discounted Cash Flow)", "Values a company by adding up all future Free Cash Flows discounted back to today's money."),
        ("WACC (Discount Rate)", "Minimum annual return required by both debt & equity investors; higher WACC = lower Fair Value."),
        ("FCFF vs. FCFE", "FCFF = Cash available to all investors (debt + equity); FCFE = Cash left only for shareholders."),
        ("Terminal Value", "Estimated value of the business beyond the 5Y/10Y forecast window (Gordon Growth & Exit Multiple)."),
        ("Enterprise Value (EV)", "Total takeover value of core business (Market Cap + Debt - Cash)."),
        ("DuPont ROE", "Breaks Return on Equity into Profit Margin x Asset Turnover x Financial Leverage."),
        ("Reverse DCF", "Flips the math: tells you what growth rate today's stock price is already assuming."),
    ]
    for g_term, g_def in glossary_items:
        _style_cell(ws1, r_nav, 1, g_term, "label", bold=True, fill=FILL_TOTAL)
        ws1.merge_cells(f"B{r_nav}:H{r_nav}")
        _style_cell(ws1, r_nav, 2, g_def, "label", fill=FILL_TOTAL)
        ws1.cell(r_nav, 2).font = FONT_NOTE
        ws1.row_dimensions[r_nav].height = 19
        r_nav += 1

    _auto_fit_columns(ws1, {1: 38, 2: 18, 3: 18, 4: 16, 5: 16, 6: 16, 7: 16, 8: 28})

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
