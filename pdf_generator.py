"""
pdf_generator.py
----------------
Generates a crisp 4-Page Boardroom PDF Equity Research Report (.pdf)
using ReportLab + high-DPI Matplotlib charts.
"""

from __future__ import annotations

import datetime
import io
import os
from typing import Any, Dict, List

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    Image,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

# Register DejaVuSans (bundled with matplotlib) so '₹' renders cleanly in ReportLab
_FONT_REG = "Helvetica"
_FONT_BOLD = "Helvetica-Bold"
_FONT_ITALIC = "Helvetica-Oblique"
try:
    _ttf_dir = os.path.join(matplotlib.get_data_path(), "fonts", "ttf")
    _reg_path = os.path.join(_ttf_dir, "DejaVuSans.ttf")
    _bold_path = os.path.join(_ttf_dir, "DejaVuSans-Bold.ttf")
    _ital_path = os.path.join(_ttf_dir, "DejaVuSans-Oblique.ttf")
    if os.path.exists(_reg_path) and os.path.exists(_bold_path):
        pdfmetrics.registerFont(TTFont("DejaVu", _reg_path))
        pdfmetrics.registerFont(TTFont("DejaVu-Bold", _bold_path))
        _FONT_REG = "DejaVu"
        _FONT_BOLD = "DejaVu-Bold"
        if os.path.exists(_ital_path):
            pdfmetrics.registerFont(TTFont("DejaVu-Oblique", _ital_path))
            _FONT_ITALIC = "DejaVu-Oblique"
except Exception:
    pass

NAVY = colors.HexColor("#1E3A5F")
SLATE = colors.HexColor("#334155")
MUTED = colors.HexColor("#64748B")
LIGHT_BG = colors.HexColor("#F8FAFC")
ACCENT_BG = colors.HexColor("#EFF6FF")
BORDER_CLR = colors.HexColor("#CBD5E1")
GREEN_TXT = colors.HexColor("#15803D")
GREEN_BG = colors.HexColor("#DCFCE7")
AMBER_TXT = colors.HexColor("#B45309")
AMBER_BG = colors.HexColor("#FEF3C7")
RED_TXT = colors.HexColor("#B91C1C")
RED_BG = colors.HexColor("#FEE2E2")
BLUE_ACCENT = colors.HexColor("#1D4ED8")


def _fmt_curr(val: float, sym: str, dec: int = 2) -> str:
    if val < 0:
        return f"({sym}{abs(val):,.{dec}f})"
    return f"{sym}{val:,.{dec}f}"


def _fmt_num(val: float, dec: int = 0) -> str:
    if val < 0:
        return f"({abs(val):,.{dec}f})"
    return f"{val:,.{dec}f}"


def _chart_football_field(model: Dict[str, Any]) -> io.BytesIO:
    """Create crisp Matplotlib Valuation Football Field horizontal bar chart."""
    ff = model["summary"]["football_field"]
    cmp = model["summary"]["cmp"]
    target = model["summary"]["blended_fair_value"]
    sym = model["meta"]["currency_symbol"]

    labels = [item["label"] for item in ff][::-1]
    lows = [item["low"] for item in ff][::-1]
    highs = [item["high"] for item in ff][::-1]
    mids = [item["mid"] for item in ff][::-1]
    widths = [max(0.01, h - l) for l, h in zip(lows, highs)]

    fig, ax = plt.subplots(figsize=(7.2, 2.7), dpi=220)
    y_pos = np.arange(len(labels))
    bars = ax.barh(y_pos, widths, left=lows, height=0.52, color="#2563EB", alpha=0.86, edgecolor="#1E3A5F", linewidth=0.8)

    for i, (l, m, h) in enumerate(zip(lows, mids, highs)):
        if h > 0:
            ax.plot(m, i, "o", color="#FFFFFF", markersize=4.5, markeredgecolor="#1E3A5F", zorder=4)
            ax.text(l, i, f"{sym}{l:,.0f} ", va="center", ha="right", fontsize=7.5, color="#334155")
            ax.text(h, i, f" {sym}{h:,.0f}", va="center", ha="left", fontsize=7.5, color="#334155")

    ax.axvline(cmp, color="#DC2626", linestyle="--", linewidth=1.4, label=f"CMP: {sym}{cmp:,.1f}")
    ax.axvline(target, color="#16A34A", linestyle="-", linewidth=1.5, label=f"Blended Target: {sym}{target:,.1f}")

    ax.set_yticks(y_pos)
    ax.set_yticklabels(labels, fontsize=8.5, fontweight="bold", color="#0F172A")
    ax.set_xlabel(f"Share Price ({sym})", fontsize=8.5, color="#334155")
    ax.set_title("Valuation Football Field Comparison", fontsize=10, fontweight="bold", color="#1E3A5F", pad=8)
    ax.grid(axis="x", linestyle=":", alpha=0.5, color="#94A3B8")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    max_x = max([h for h in highs] + [cmp, target, 10])
    ax.set_xlim(left=0, right=max_x * 1.18)
    ax.legend(loc="lower right", fontsize=7.5, frameon=True, facecolor="#FFFFFF", edgecolor="#CBD5E1")
    plt.tight_layout()

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=220)
    plt.close(fig)
    buf.seek(0)
    return buf


def _chart_5yr_trend(model: Dict[str, Any]) -> io.BytesIO:
    """Create 5-Year Revenue, EBITDA, and Net Income chart."""
    hist = model["historical"]
    years = hist["years"]
    rev = hist["revenue"]
    ebitda = hist["ebitda"]
    ni = hist["net_income"]
    unit = model["meta"]["unit_label"]

    fig, ax1 = plt.subplots(figsize=(7.2, 2.55), dpi=220)
    x = np.arange(len(years))
    w = 0.26

    ax1.bar(x - w, rev, width=w, label="Revenue", color="#1E3A5F")
    ax1.bar(x, ebitda, width=w, label="EBITDA", color="#3B82F6")
    ax1.bar(x + w, ni, width=w, label="Net Profit", color="#10B981")

    ax1.set_xticks(x)
    ax1.set_xticklabels(years, fontsize=8.5, fontweight="bold", color="#0F172A")
    ax1.set_ylabel(unit, fontsize=8.5, color="#334155")
    ax1.set_title(f"5-Year Revenue, EBITDA & Net Profit Trend ({unit})", fontsize=10, fontweight="bold", color="#1E3A5F", pad=8)
    ax1.grid(axis="y", linestyle=":", alpha=0.5, color="#94A3B8")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(loc="upper left", fontsize=7.5, ncol=3, frameon=True, facecolor="#FFFFFF")
    plt.tight_layout()

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=220)
    plt.close(fig)
    buf.seek(0)
    return buf


def _chart_dupont(model: Dict[str, Any]) -> io.BytesIO:
    """Create DuPont ROE Driver visual across 5 years."""
    hist = model["historical"]
    ratios = model["ratios"]
    years = hist["years"]
    nm = [v * 100.0 for v in ratios["dupont_net_margin"]]
    roe = [v * 100.0 for v in ratios["dupont_roe_3step"]]
    at = ratios["dupont_asset_turnover"]
    em = ratios["dupont_equity_multiplier"]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.2, 2.3), dpi=220)
    x = np.arange(len(years))

    ax1.plot(x, roe, marker="o", linewidth=2, color="#1D4ED8", label="ROE (%)")
    ax1.plot(x, nm, marker="s", linewidth=1.8, color="#10B981", label="Net Margin (%)")
    ax1.set_xticks(x)
    ax1.set_xticklabels(years, fontsize=7.5)
    ax1.set_title("ROE vs Net Profit Margin (%)", fontsize=9, fontweight="bold", color="#1E3A5F")
    ax1.grid(True, linestyle=":", alpha=0.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(fontsize=7)

    ax2.bar(x - 0.16, at, width=0.32, color="#0EA5E9", label="Asset Turnover (x)")
    ax2.bar(x + 0.16, em, width=0.32, color="#F59E0B", label="Equity Multiplier (x)")
    ax2.set_xticks(x)
    ax2.set_xticklabels(years, fontsize=7.5)
    ax2.set_title("Efficiency & Leverage Drivers (x)", fontsize=9, fontweight="bold", color="#1E3A5F")
    ax2.grid(axis="y", linestyle=":", alpha=0.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.legend(fontsize=7)

    plt.tight_layout()
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=220)
    plt.close(fig)
    buf.seek(0)
    return buf


def generate_pdf_report(model: Dict[str, Any]) -> bytes:
    """Build the 4-Page Boardroom Equity Research PDF Report and return bytes."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=14 * mm,
        rightMargin=14 * mm,
        topMargin=12 * mm,
        bottomMargin=12 * mm,
        title=f"{model['meta']['company_name']} ({model['meta']['ticker']}) Equity Research Report",
    )

    styles = getSampleStyleSheet()
    st_h1 = ParagraphStyle("H1", parent=styles["Normal"], fontName=_FONT_BOLD, fontSize=16, textColor=colors.white, leading=20)
    st_sub = ParagraphStyle("Sub", parent=styles["Normal"], fontName=_FONT_REG, fontSize=8.5, textColor=colors.HexColor("#E2E8F0"), leading=11)
    st_sec = ParagraphStyle("Sec", parent=styles["Normal"], fontName=_FONT_BOLD, fontSize=10.5, textColor=NAVY, spaceBefore=6, spaceAfter=4)
    st_body = ParagraphStyle("Body", parent=styles["Normal"], fontName=_FONT_REG, fontSize=8.5, textColor=SLATE, leading=12)
    st_small = ParagraphStyle("Small", parent=styles["Normal"], fontName=_FONT_ITALIC, fontSize=7.5, textColor=MUTED, leading=10)
    st_card_lbl = ParagraphStyle("CardLbl", parent=styles["Normal"], fontName=_FONT_REG, fontSize=7.5, textColor=MUTED, alignment=TA_CENTER)
    st_card_val = ParagraphStyle("CardVal", parent=styles["Normal"], fontName=_FONT_BOLD, fontSize=12.5, textColor=NAVY, alignment=TA_CENTER, leading=16)
    st_th = ParagraphStyle("TH", parent=styles["Normal"], fontName=_FONT_BOLD, fontSize=7.5, textColor=colors.white, alignment=TA_CENTER, leading=9.5)
    st_th_left = ParagraphStyle("THL", parent=st_th, alignment=TA_LEFT)
    st_td = ParagraphStyle("TD", parent=styles["Normal"], fontName=_FONT_REG, fontSize=7.5, textColor=SLATE, alignment=TA_LEFT, leading=9.5)
    st_td_b = ParagraphStyle("TDB", parent=st_td, fontName=_FONT_BOLD)
    st_td_c = ParagraphStyle("TDC", parent=st_td, alignment=TA_CENTER)

    meta = model["meta"]
    mkt = model["market"]
    summ = model["summary"]
    hist = model["historical"]
    cagrs = model["cagrs"]
    ratios = model["ratios"]
    wacc = model["wacc"]
    base_scen = model["scenarios"]["Base"]
    bull_scen = model["scenarios"]["Bull"]
    bear_scen = model["scenarios"]["Bear"]
    peers = model["peer_comps"]
    health = model["health_audit"]

    sym = meta["currency_symbol"]
    unit = meta["unit_label"]
    today_str = datetime.date.today().strftime("%d %b %Y")
    W = 182 * mm  # usable page width

    def header_banner(page_tag: str) -> Table:
        t = Table(
            [[
                Paragraph(f"EQUITY RESEARCH REPORT — {meta['company_name'].upper()} ({meta['ticker']})", st_h1),
                Paragraph(f"Page {page_tag} of 4<br/>{today_str}", ParagraphStyle("PR", parent=st_sub, alignment=TA_RIGHT)),
            ],
            [
                Paragraph(f"Sector: {meta['sector']}  |  Industry: {meta['industry']}  |  Unit: {unit}  |  Basis: {meta['basis_actual']}", st_sub),
                "",
            ]],
            colWidths=[W * 0.78, W * 0.22],
        )
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), NAVY),
            ("SPAN", (0, 1), (1, 1)),
            ("TOPPADDING", (0, 0), (-1, 0), 7),
            ("BOTTOMPADDING", (0, 1), (-1, 1), 6),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ]))
        return t

    story: List[Any] = []

    # =========================================================================
    # PAGE 1: EXECUTIVE SUMMARY & VALUATION VERDICT
    # =========================================================================
    story.append(header_banner("1"))
    story.append(Spacer(1, 5 * mm))

    # Verdict Banner
    verdict = summ["verdict"]
    v_bg = GREEN_BG if verdict == "UNDERVALUED" else (RED_BG if verdict == "OVERVALUED" else AMBER_BG)
    v_txt = GREEN_TXT if verdict == "UNDERVALUED" else (RED_TXT if verdict == "OVERVALUED" else AMBER_TXT)
    up_sign = "+" if summ["upside_pct"] >= 0 else ""

    verdict_tbl = Table([[
        Paragraph(f"<b>CURRENT MARKET PRICE</b><br/><font size=14>{_fmt_curr(summ['cmp'], sym)}</font>", ParagraphStyle("V1", parent=st_body, alignment=TA_CENTER)),
        Paragraph(f"<b>BLENDED FAIR TARGET</b><br/><font size=14 color='#1D4ED8'>{_fmt_curr(summ['blended_fair_value'], sym)}</font>", ParagraphStyle("V2", parent=st_body, alignment=TA_CENTER)),
        Paragraph(f"<b>IMPLIED UPSIDE / DOWNSIDE</b><br/><font size=14>{up_sign}{summ['upside_pct']:.1f}%</font>", ParagraphStyle("V3", parent=st_body, alignment=TA_CENTER)),
        Paragraph(f"<b>VALUATION VERDICT</b><br/><font size=12><b>{verdict}</b></font>", ParagraphStyle("V4", parent=st_body, textColor=v_txt, alignment=TA_CENTER)),
    ]], colWidths=[W * 0.24, W * 0.26, W * 0.24, W * 0.26])
    verdict_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (2, 0), ACCENT_BG),
        ("BACKGROUND", (3, 0), (3, 0), v_bg),
        ("BOX", (0, 0), (-1, -1), 1, BORDER_CLR),
        ("INNERGRID", (0, 0), (-1, -1), 0.5, BORDER_CLR),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]))
    story.append(verdict_tbl)
    story.append(Spacer(1, 4 * mm))

    # 4 Key Cards
    cards_tbl = Table([[
        Paragraph("DCF Fair Value (Base)", st_card_lbl),
        Paragraph("Peer Comps Fair Price", st_card_lbl),
        Paragraph("Discount Rate (WACC)", st_card_lbl),
        Paragraph("Health Audit Score", st_card_lbl),
    ], [
        Paragraph(_fmt_curr(summ["dcf_fair_price"], sym), st_card_val),
        Paragraph(_fmt_curr(summ["peer_fair_price"], sym), st_card_val),
        Paragraph(f"{summ['wacc_pct']:.2f}%", st_card_val),
        Paragraph(f"{summ['health_score']} / 8", st_card_val),
    ]], colWidths=[W / 4] * 4)
    cards_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT_BG),
        ("BOX", (0, 0), (-1, -1), 0.75, BORDER_CLR),
        ("LINEBEFORE", (1, 0), (-1, -1), 0.5, BORDER_CLR),
        ("TOPPADDING", (0, 0), (-1, 0), 6),
        ("BOTTOMPADDING", (0, 1), (-1, 1), 7),
    ]))
    story.append(cards_tbl)
    story.append(Spacer(1, 4 * mm))

    # Football Field Image
    ff_buf = _chart_football_field(model)
    story.append(Image(ff_buf, width=W, height=66 * mm))
    story.append(Spacer(1, 3 * mm))

    # Key Snapshot + Business Summary
    story.append(Paragraph("COMPANY OVERVIEW & VALUATION THESIS", st_sec))
    summary_text = meta["summary"]
    if len(summary_text) > 520:
        summary_text = summary_text[:517].rsplit(" ", 1)[0] + "..."
    story.append(Paragraph(summary_text, st_body))
    story.append(Spacer(1, 3 * mm))

    snap_data = [
        ["Market Capitalization", f"{_fmt_num(mkt['market_cap'], 1)} {unit}", "52-Week Range", f"{_fmt_curr(mkt['low_52w'], sym)} – {_fmt_curr(mkt['high_52w'], sym)}"],
        ["Latest Annual Revenue", f"{_fmt_num(hist['revenue'][-1], 1)} {unit}", "3Y Revenue CAGR", f"{cagrs['rev_3y']:.1f}%"],
        ["Latest EBITDA (Margin)", f"{_fmt_num(hist['ebitda'][-1], 1)} ({ratios['ebitda_margin'][-1]*100:.1f}%)", "Latest Net Profit (ROE)", f"{_fmt_num(hist['net_income'][-1], 1)} ({ratios['roe'][-1]*100:.1f}%)"],
        ["Forecast Horizon", f"{model['forecast_years']} Years ({meta['basis_requested']})", "Bull / Bear DCF Range", f"{_fmt_curr(summ['dcf_bear_price'], sym)} – {_fmt_curr(summ['dcf_bull_price'], sym)}"],
    ]
    snap_tbl = Table(snap_data, colWidths=[W * 0.24, W * 0.26, W * 0.24, W * 0.26])
    snap_tbl.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, -1), _FONT_REG),
        ("FONTNAME", (0, 0), (0, -1), _FONT_BOLD),
        ("FONTNAME", (2, 0), (2, -1), _FONT_BOLD),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("TEXTCOLOR", (0, 0), (-1, -1), SLATE),
        ("BACKGROUND", (0, 0), (0, -1), LIGHT_BG),
        ("BACKGROUND", (2, 0), (2, -1), LIGHT_BG),
        ("GRID", (0, 0), (-1, -1), 0.5, BORDER_CLR),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(snap_tbl)

    # =========================================================================
    # PAGE 2: HISTORICAL PERFORMANCE & DUPONT QUALITY ANALYSIS
    # =========================================================================
    story.append(PageBreak())
    story.append(header_banner("2"))
    story.append(Spacer(1, 4 * mm))
    story.append(Paragraph("5-YEAR HISTORICAL PERFORMANCE & GROWTH CAGRs", st_sec))

    h_tbl_rows = [["Metric (" + unit + ")", *hist["years"], "3Y CAGR", "5Y CAGR"]]
    h_specs = [
        ("Revenue", hist["revenue"], 0, f"{cagrs['rev_3y']:.1f}%", f"{cagrs['rev_5y']:.1f}%"),
        ("EBITDA", hist["ebitda"], 0, f"{cagrs['ebitda_3y']:.1f}%", f"{cagrs['ebitda_5y']:.1f}%"),
        ("EBITDA Margin %", [v * 100 for v in ratios["ebitda_margin"]], 1, "-", "-"),
        ("Net Profit (PAT)", hist["net_income"], 0, f"{cagrs['ni_3y']:.1f}%", f"{cagrs['ni_5y']:.1f}%"),
        ("Net Profit Margin %", [v * 100 for v in ratios["net_margin"]], 1, "-", "-"),
        ("Operating Cash Flow", hist["cfo"], 0, "-", "-"),
        ("Free Cash Flow (FCF)", hist["fcf"], 0, "-", "-"),
    ]
    for lbl, arr, dec, c3, c5 in h_specs:
        suffix = "%" if "%" in lbl else ""
        h_tbl_rows.append([lbl, *[f"{_fmt_num(v, dec)}{suffix}" for v in arr], c3, c5])

    h_tbl = Table(h_tbl_rows, colWidths=[W * 0.28] + [W * 0.104] * 5 + [W * 0.10] * 2)
    h_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), _FONT_BOLD),
        ("FONTNAME", (0, 1), (-1, -1), _FONT_REG),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("ALIGN", (0, 0), (0, -1), "LEFT"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, LIGHT_BG]),
        ("GRID", (0, 0), (-1, -1), 0.5, BORDER_CLR),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(h_tbl)
    story.append(Spacer(1, 3 * mm))

    trend_buf = _chart_5yr_trend(model)
    story.append(Image(trend_buf, width=W, height=60 * mm))
    story.append(Spacer(1, 3 * mm))

    story.append(Paragraph("DUPONT ROE QUALITY DECOMPOSITION (3-STEP & 5-STEP)", st_sec))
    story.append(Paragraph(f"<b>Diagnostic Verdict:</b> {ratios['dupont_verdict']}", st_body))
    story.append(Spacer(1, 2 * mm))
    dp_buf = _chart_dupont(model)
    story.append(Image(dp_buf, width=W, height=52 * mm))

    # =========================================================================
    # PAGE 3: INTRINSIC DCF VALUATION & PEER COMPS
    # =========================================================================
    story.append(PageBreak())
    story.append(header_banner("3"))
    story.append(Spacer(1, 4 * mm))

    story.append(Paragraph("COST OF CAPITAL (CAPM / WACC) & SCENARIO VALUATION SUMMARY", st_sec))
    w_tbl = Table([
        [Paragraph("Risk-Free Rate (Rf)", st_td_b), f"{wacc['rf']*100:.2f}%", Paragraph("Equity Beta", st_td_b), f"{wacc['beta']:.2f}x", Paragraph("Cost of Equity (Ke)", st_td_b), f"{wacc['ke']*100:.2f}%"],
        [Paragraph("Pre-Tax Cost of Debt", st_td_b), f"{wacc['kd_pre']*100:.2f}%", Paragraph("After-Tax Kd", st_td_b), f"{wacc['kd_after']*100:.2f}%", Paragraph("Final WACC", st_td_b), f"{wacc['wacc']*100:.2f}%"],
        [Paragraph("Bear DCF Price", st_td_b), _fmt_curr(bear_scen["dcf"]["price_dcf_blended"], sym), Paragraph("Base DCF Price", st_td_b), _fmt_curr(base_scen["dcf"]["price_dcf_blended"], sym), Paragraph("Bull DCF Price", st_td_b), _fmt_curr(bull_scen["dcf"]["price_dcf_blended"], sym)],
    ], colWidths=[W * 0.21, W * 0.12, W * 0.17, W * 0.13, W * 0.23, W * 0.14])
    w_tbl.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, -1), _FONT_REG),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("ALIGN", (1, 0), (1, -1), "RIGHT"),
        ("ALIGN", (3, 0), (3, -1), "RIGHT"),
        ("ALIGN", (5, 0), (5, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT_BG),
        ("BACKGROUND", (4, 1), (5, 1), ACCENT_BG),
        ("GRID", (0, 0), (-1, -1), 0.5, BORDER_CLR),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(w_tbl)
    story.append(Spacer(1, 3 * mm))

    # Forecast FCFF Table (show up to 5 columns cleanly: all 5 if 5Y, or Y1,Y2,Y5,Y8,Y10 if 10Y)
    fy = model["forecast_years"]
    pick_idx = list(range(fy)) if fy <= 5 else [0, 2, 4, 7, 9]
    st_b = base_scen["statements"]
    dcf_b = base_scen["dcf"]
    story.append(Paragraph(f"BASE CASE FCFF PROJECTION ({fy}-YEAR HORIZON) & EV-TO-EQUITY BRIDGE", st_sec))

    proj_hdr = [f"Line Item ({unit})"] + [base_scen["years"][i] for i in pick_idx]
    proj_rows = [
        proj_hdr,
        ["Revenue"] + [_fmt_num(st_b["revenue"][i], 0) for i in pick_idx],
        ["EBITDA"] + [_fmt_num(st_b["ebitda"][i], 0) for i in pick_idx],
        ["NOPAT"] + [_fmt_num(st_b["nopat"][i], 0) for i in pick_idx],
        ["Unlevered FCF (FCFF)"] + [_fmt_num(st_b["fcff"][i], 0) for i in pick_idx],
        ["PV of FCFF"] + [_fmt_num(st_b["pv_fcff"][i], 0) for i in pick_idx],
    ]
    p_tbl = Table(proj_rows, colWidths=[W * 0.30] + [W * 0.14] * len(pick_idx))
    p_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), _FONT_BOLD),
        ("FONTNAME", (0, 1), (-1, -1), _FONT_REG),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, LIGHT_BG]),
        ("GRID", (0, 0), (-1, -1), 0.5, BORDER_CLR),
        ("TOPPADDING", (0, 0), (-1, -1), 3.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
    ]))
    story.append(p_tbl)
    story.append(Spacer(1, 2.5 * mm))

    bridge_tbl = Table([
        [
            Paragraph("DCF Method", st_th_left),
            Paragraph("PV of FCFF", st_th),
            Paragraph("PV of Terminal", st_th),
            Paragraph("Enterprise Val", st_th),
            Paragraph("Less Net Debt", st_th),
            Paragraph("Equity Value", st_th),
            Paragraph("Fair Price", st_th),
        ],
        ["Gordon Growth", _fmt_num(dcf_b["sum_pv_fcff"], 0), _fmt_num(dcf_b["pv_tv_gordon"], 0), _fmt_num(dcf_b["ev_gordon"], 0), _fmt_num(dcf_b["latest_debt"] - dcf_b["latest_cash"], 0), _fmt_num(dcf_b["eq_gordon"], 0), _fmt_curr(dcf_b["price_gordon"], sym)],
        ["Exit EV/EBITDA", _fmt_num(dcf_b["sum_pv_fcff"], 0), _fmt_num(dcf_b["pv_tv_exit"], 0), _fmt_num(dcf_b["ev_exit"], 0), _fmt_num(dcf_b["latest_debt"] - dcf_b["latest_cash"], 0), _fmt_num(dcf_b["eq_exit"], 0), _fmt_curr(dcf_b["price_exit"], sym)],
        ["FCFE (Cost of Eq)", "-", "-", "-", "-", _fmt_num(dcf_b["eq_fcfe"], 0), _fmt_curr(dcf_b["price_fcfe"], sym)],
    ], colWidths=[W * 0.18, W * 0.13, W * 0.15, W * 0.15, W * 0.13, W * 0.13, W * 0.13])
    bridge_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), SLATE),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), _FONT_BOLD),
        ("FONTNAME", (0, 1), (-1, -1), _FONT_REG),
        ("FONTNAME", (-1, 1), (-1, -1), _FONT_BOLD),
        ("FONTSIZE", (0, 0), (-1, -1), 7.5),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("GRID", (0, 0), (-1, -1), 0.5, BORDER_CLR),
        ("TOPPADDING", (0, 0), (-1, -1), 3.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
    ]))
    story.append(bridge_tbl)
    story.append(Spacer(1, 3.5 * mm))

    # Peer Comps Table
    story.append(Paragraph("RELATIVE VALUATION: SECTOR PEER COMPARISON", st_sec))
    peer_rows_tbl = [["Company", "Ticker", f"Price ({sym})", "P/E (x)", "EV/EBITDA", "EV/Sales", "P/B (x)", "ROE %"]]
    for p in peers["peers"][:7]:
        peer_rows_tbl.append([
            p["name"][:24],
            p["ticker"],
            _fmt_curr(p["price"], sym),
            f"{p['pe']:.1f}" if p["pe"] > 0 else "-",
            f"{p['ev_ebitda']:.1f}" if p["ev_ebitda"] > 0 else "-",
            f"{p['ev_sales']:.1f}" if p["ev_sales"] > 0 else "-",
            f"{p['pb']:.1f}" if p["pb"] > 0 else "-",
            f"{p['roe_pct']:.1f}%",
        ])
    med = peers["medians"]
    peer_rows_tbl.append(["Peer Median", "-", "-", f"{med['pe']:.1f}", f"{med['ev_ebitda']:.1f}", f"{med['ev_sales']:.1f}", f"{med['pb']:.1f}", f"{med['roe_pct']:.1f}%"])
    imp = peers["implied_prices"]
    peer_rows_tbl.append(["Implied Fair Price", "-", _fmt_curr(imp["blended_peer_price"], sym), _fmt_curr(imp["pe_median"], sym), _fmt_curr(imp["ev_ebitda_median"], sym), _fmt_curr(imp["ev_sales_median"], sym), _fmt_curr(imp["pb_median"], sym), "-"])

    ptbl = Table(peer_rows_tbl, colWidths=[W * 0.25, W * 0.13, W * 0.12, W * 0.09, W * 0.11, W * 0.10, W * 0.10, W * 0.10])
    ptbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), _FONT_BOLD),
        ("FONTNAME", (0, 1), (-1, -1), _FONT_REG),
        ("FONTNAME", (0, -2), (-1, -1), _FONT_BOLD),
        ("BACKGROUND", (0, -2), (-1, -2), LIGHT_BG),
        ("BACKGROUND", (0, -1), (-1, -1), ACCENT_BG),
        ("FONTSIZE", (0, 0), (-1, -1), 7.5),
        ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
        ("GRID", (0, 0), (-1, -1), 0.5, BORDER_CLR),
        ("TOPPADDING", (0, 0), (-1, -1), 3.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
    ]))
    story.append(ptbl)

    # =========================================================================
    # PAGE 4: 8-POINT HEALTH AUDIT + REVERSE DCF
    # =========================================================================
    story.append(PageBreak())
    story.append(header_banner("4"))
    story.append(Spacer(1, 4 * mm))

    story.append(Paragraph(f"8-POINT CREDIT, CASH & QUALITY HEALTH AUDIT  (SCORE: {health['score']} / 8)", st_sec))
    h_audit_rows = [[
        Paragraph("#", st_th),
        Paragraph("Audit Criterion", st_th_left),
        Paragraph("Actual", st_th),
        Paragraph("Benchmark", st_th),
        Paragraph("Status", st_th),
        Paragraph("Analytical Note", st_th_left),
    ]]
    badge_styles = []
    for idx, c in enumerate(health["checks"], start=1):
        val_str = f"{c['value']:.1f}%" if c["unit"] == "%" else (f"{c['value']:.2f}x" if c["unit"] == "x" else f"{_fmt_num(c['value'], 1)} {unit}")
        h_audit_rows.append([
            str(c["id"]),
            Paragraph(c["metric"], st_td_b),
            Paragraph(val_str, st_td_c),
            Paragraph(c["threshold"], st_td_c),
            c["badge"],
            Paragraph(c["note"], st_td),
        ])
        bg = GREEN_BG if c["badge"] == "SAFE" else (AMBER_BG if c["badge"] == "WATCH" else RED_BG)
        fg = GREEN_TXT if c["badge"] == "SAFE" else (AMBER_TXT if c["badge"] == "WATCH" else RED_TXT)
        badge_styles.append(("BACKGROUND", (4, idx), (4, idx), bg))
        badge_styles.append(("TEXTCOLOR", (4, idx), (4, idx), fg))
        badge_styles.append(("FONTNAME", (4, idx), (4, idx), _FONT_BOLD))

    htbl = Table(h_audit_rows, colWidths=[W * 0.04, W * 0.25, W * 0.13, W * 0.13, W * 0.09, W * 0.36])
    htbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), _FONT_BOLD),
        ("FONTNAME", (0, 1), (-1, -1), _FONT_REG),
        ("FONTSIZE", (0, 0), (-1, -1), 7.5),
        ("ALIGN", (0, 0), (0, -1), "CENTER"),
        ("ALIGN", (4, 1), (4, -1), "CENTER"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, LIGHT_BG]),
        ("GRID", (0, 0), (-1, -1), 0.5, BORDER_CLR),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
        *badge_styles,
    ]))
    story.append(htbl)
    story.append(Spacer(1, 5 * mm))

    # Reverse DCF
    rdcf = health["reverse_dcf"]
    story.append(Paragraph("REVERSE DCF: MARKET-IMPLIED GROWTH EXPECTATION", st_sec))
    rdcf_tbl = Table([
        [
            Paragraph("Current Market Price (CMP)", st_th),
            Paragraph("Market-Implied Growth", st_th),
            Paragraph("Base Case Growth", st_th),
            Paragraph("Expectation Gap", st_th),
        ],
        [_fmt_curr(rdcf["cmp"], sym), f"{rdcf['implied_growth_rate']*100:.1f}%", f"{rdcf['base_growth_rate']*100:.1f}%", f"{rdcf['growth_gap']*100:+.1f}%"],
    ], colWidths=[W / 4] * 4)
    rdcf_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), SLATE),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), _FONT_BOLD),
        ("FONTNAME", (0, 1), (-1, 1), _FONT_BOLD),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("BACKGROUND", (0, 1), (-1, 1), ACCENT_BG),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("GRID", (0, 0), (-1, -1), 0.5, BORDER_CLR),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(rdcf_tbl)
    story.append(Spacer(1, 2.5 * mm))
    story.append(Paragraph(f"<b>Interpretation:</b> {rdcf['interpretation']}", st_body))
    story.append(Spacer(1, 6 * mm))

    # Methodology & Disclaimer
    story.append(Paragraph("VALUATION METHODOLOGY & DISCLAIMER", st_sec))
    story.append(Paragraph(
        "This report was automatically generated by KillExcel Institutional Valuation Engine using live market data "
        "(Yahoo Finance) and standardized financial modeling frameworks (3-Statement Integration, CAPM WACC, FCFF/FCFE DCF, "
        "Relative Peer Multiples, and 8-Point Credit/Cash Audit). Blended Target Price combines Intrinsic DCF (50%) and "
        "Sector Peer Comps (50%) where peer data is available.",
        st_small,
    ))
    story.append(Spacer(1, 2 * mm))
    story.append(Paragraph(
        "Disclaimer: This document is provided solely for educational, academic, and analytical research purposes. "
        "It does not constitute investment advice or a solicitation to buy or sell any security.",
        st_small,
    ))

    doc.build(story)
    buf.seek(0)
    return buf.getvalue()
