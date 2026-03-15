"""
pdf_report.py  —  engine/ folder mein jaayegi
Kaam: output/kpi/kpi_monthly.csv + kpi_summary.csv se
      investor-ready PDF Executive Summary banao.

Usage:
  python engine/pdf_report.py
"""

import os
import json
import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import inch, cm
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table,
    TableStyle, HRFlowable, PageBreak, KeepTogether
)

# ── Paths ──────────────────────────────────────────────────────
ROOT_DIR   = Path(__file__).parent.parent
KPI_DIR    = ROOT_DIR / "output" / "kpi"
REPORT_DIR = ROOT_DIR / "output" / "reports"
os.makedirs(REPORT_DIR, exist_ok=True)

# ── Config ─────────────────────────────────────────────────────
_cfg = ROOT_DIR / "config.json"
if _cfg.exists():
    with open(_cfg) as f:
        config = json.load(f)
    COMPANY = config.get("company_name", "Company")
else:
    config  = {}
    COMPANY = "Company"

# ── Thresholds (config mein nahi hain to defaults) ─────────────
TH = config.get("thresholds", {})
TH_CHURN_GOOD    = TH.get("churn_rate_healthy",    2.0)
TH_CHURN_BAD     = TH.get("churn_rate_critical",   5.0)
TH_LTV_CAC       = TH.get("ltv_cac_healthy",       3.0)
TH_RUNWAY_SAFE   = TH.get("runway_months_safe",    12.0)
TH_RUNWAY_CRIT   = TH.get("runway_months_critical", 6.0)
TH_PAYBACK       = TH.get("cac_payback_months",    18.0)
TH_GROSS_MARGIN  = TH.get("gross_margin_pct",      70.0)

# ── Currency ───────────────────────────────────────────────────
CUR = "Rs."   # ReportLab built-in fonts mein rupee sign nahi hota

# ── Color palette ──────────────────────────────────────────────
C_DARK_BLUE   = colors.HexColor("#1B2A4A")
C_MID_BLUE    = colors.HexColor("#2E5090")
C_LIGHT_BLUE  = colors.HexColor("#D6E4F7")
C_TEAL        = colors.HexColor("#00838F")
C_GREEN       = colors.HexColor("#1A7A4A")
C_LIGHT_GREEN = colors.HexColor("#E8F5E9")
C_RED         = colors.HexColor("#C0392B")
C_LIGHT_RED   = colors.HexColor("#FADBD8")
C_ORANGE      = colors.HexColor("#E67E22")
C_AMBER       = colors.HexColor("#FFF3CD")
C_GRAY        = colors.HexColor("#F5F7FA")
C_MID_GRAY    = colors.HexColor("#CFD8DC")
C_WHITE       = colors.white
C_BLACK       = colors.black

PAGE_W = A4[0] - 1.4 * inch   # usable width


# ═══════════════════════════════════════════════════════════════
# STYLES
# ═══════════════════════════════════════════════════════════════

def styles():
    return {
        "cover_title": ParagraphStyle(
            "cover_title", fontSize=28, textColor=C_WHITE,
            fontName="Helvetica-Bold", alignment=TA_CENTER,
            spaceAfter=6, leading=34
        ),
        "cover_sub": ParagraphStyle(
            "cover_sub", fontSize=13, textColor=C_LIGHT_BLUE,
            fontName="Helvetica", alignment=TA_CENTER,
            spaceAfter=4, leading=18
        ),
        "cover_date": ParagraphStyle(
            "cover_date", fontSize=10, textColor=C_MID_GRAY,
            fontName="Helvetica", alignment=TA_CENTER,
            spaceAfter=4
        ),
        "section": ParagraphStyle(
            "section", fontSize=13, textColor=C_DARK_BLUE,
            fontName="Helvetica-Bold",
            spaceBefore=16, spaceAfter=6
        ),
        "subsection": ParagraphStyle(
            "subsection", fontSize=11, textColor=C_MID_BLUE,
            fontName="Helvetica-Bold",
            spaceBefore=10, spaceAfter=4
        ),
        "body": ParagraphStyle(
            "body", fontSize=10, textColor=C_BLACK,
            fontName="Helvetica",
            spaceAfter=5, leading=15
        ),
        "small": ParagraphStyle(
            "small", fontSize=9, textColor=colors.HexColor("#555555"),
            fontName="Helvetica", spaceAfter=4, leading=13
        ),
        "footer": ParagraphStyle(
            "footer", fontSize=8, textColor=colors.gray,
            fontName="Helvetica", alignment=TA_CENTER
        ),
        "tbl_hdr": ParagraphStyle(
            "tbl_hdr", fontSize=9, textColor=C_WHITE,
            fontName="Helvetica-Bold", alignment=TA_CENTER
        ),
        "tbl_cell": ParagraphStyle(
            "tbl_cell", fontSize=9, textColor=C_BLACK,
            fontName="Helvetica", alignment=TA_LEFT, leading=13
        ),
        "tbl_num": ParagraphStyle(
            "tbl_num", fontSize=9, textColor=C_BLACK,
            fontName="Helvetica-Bold", alignment=TA_CENTER
        ),
    }

S = styles()


# ═══════════════════════════════════════════════════════════════
# HELPERS
# ═══════════════════════════════════════════════════════════════

def _v(val, default=0.0):
    """Safe float getter."""
    try:
        v = float(val)
        return default if (np.isnan(v) or np.isinf(v)) else v
    except:
        return default


def _fmt_cur(val):
    return f"{CUR} {_v(val):,.0f}"


def _fmt_pct(val):
    return f"{_v(val):.1f}%"


def _fmt_x(val):
    return f"{_v(val):.2f}x"


def _flag(val, good_high, warn, bad):
    v = _v(val)
    if good_high:
        if v >= warn: return "OK"
        if v >= bad:  return "WARN"
        return "BAD"
    else:
        if v <= warn: return "OK"
        if v <= bad:  return "WARN"
        return "BAD"


def flag_color(status):
    return {
        "OK":   C_LIGHT_GREEN,
        "WARN": C_AMBER,
        "BAD":  C_LIGHT_RED,
    }.get(status, C_GRAY)


def flag_emoji(status):
    return {"OK": "[OK]", "WARN": "[!!]", "BAD": "[X]"}.get(status, "")


def hr():
    return HRFlowable(width="100%", thickness=1,
                      color=C_DARK_BLUE, spaceAfter=6)


def spacer(h=0.15):
    return Spacer(1, h * inch)


def section_title(n, title):
    return Paragraph(f"{n}.  {title}", S["section"])


def make_table(data, col_widths, hdr_bg=C_DARK_BLUE,
               stripe=True, fontsize=9):
    t = Table(data, colWidths=col_widths, repeatRows=1)
    style = [
        ("BACKGROUND",    (0, 0), (-1, 0), hdr_bg),
        ("TEXTCOLOR",     (0, 0), (-1, 0), C_WHITE),
        ("FONTNAME",      (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE",      (0, 0), (-1, 0), fontsize),
        ("ALIGN",         (0, 0), (-1, 0), "CENTER"),
        ("FONTNAME",      (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE",      (0, 1), (-1, -1), fontsize),
        ("TOPPADDING",    (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING",   (0, 0), (-1, -1), 7),
        ("RIGHTPADDING",  (0, 0), (-1, -1), 7),
        ("GRID",          (0, 0), (-1, -1), 0.4,
         colors.HexColor("#CCCCCC")),
        ("VALIGN",        (0, 0), (-1, -1), "MIDDLE"),
    ]
    if stripe:
        for i in range(1, len(data)):
            bg = C_GRAY if i % 2 == 1 else C_WHITE
            style.append(("BACKGROUND", (0, i), (-1, i), bg))
    t.setStyle(TableStyle(style))
    return t


def insight_box(emoji_text, text, status="OK"):
    bg     = flag_color(status)
    border = (C_GREEN if status == "OK" else
              C_ORANGE if status == "WARN" else C_RED)
    data = [[f"{emoji_text}  {text}"]]
    t = Table(data, colWidths=[PAGE_W])
    t.setStyle(TableStyle([
        ("BACKGROUND",    (0, 0), (0, 0), bg),
        ("TEXTCOLOR",     (0, 0), (0, 0), C_DARK_BLUE),
        ("FONTNAME",      (0, 0), (0, 0), "Helvetica"),
        ("FONTSIZE",      (0, 0), (0, 0), 9.5),
        ("TOPPADDING",    (0, 0), (0, 0), 9),
        ("BOTTOMPADDING", (0, 0), (0, 0), 9),
        ("LEFTPADDING",   (0, 0), (0, 0), 14),
        ("BOX",           (0, 0), (0, 0), 1.2, border),
    ]))
    return t


def kpi_card_row(cards):
    """
    cards = list of (label, value_str, status) tuples — max 4 per row
    Returns a Table that looks like hero KPI cards.
    """
    n = len(cards)
    w = PAGE_W / n

    label_row = []
    value_row = []
    for label, val_str, status in cards:
        bg = flag_color(status)
        label_row.append(
            Paragraph(f"<b>{label}</b>",
                      ParagraphStyle("cl", fontSize=8, textColor=C_DARK_BLUE,
                                     fontName="Helvetica-Bold",
                                     alignment=TA_CENTER))
        )
        value_row.append(
            Paragraph(val_str,
                      ParagraphStyle("cv", fontSize=14, textColor=C_DARK_BLUE,
                                     fontName="Helvetica-Bold",
                                     alignment=TA_CENTER))
        )

    col_w = [w] * n
    data  = [label_row, value_row]
    t = Table(data, colWidths=col_w)

    style = [
        ("TOPPADDING",    (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("LEFTPADDING",   (0, 0), (-1, -1), 4),
        ("RIGHTPADDING",  (0, 0), (-1, -1), 4),
        ("GRID",          (0, 0), (-1, -1), 0.5,
         colors.HexColor("#CCCCCC")),
        ("VALIGN",        (0, 0), (-1, -1), "MIDDLE"),
    ]
    for i, (_, __, status) in enumerate(cards):
        bg = flag_color(status)
        style.append(("BACKGROUND", (i, 0), (i, -1), bg))
    t.setStyle(TableStyle(style))
    return t


# ═══════════════════════════════════════════════════════════════
# AUTO INSIGHTS — kpi_summary se generate hoti hain
# ═══════════════════════════════════════════════════════════════

def generate_insights(kpi_s):
    insights = []

    # Churn
    churn = _v(kpi_s.get("avg_monthly_churn_rate_pct", 0))
    if churn <= TH_CHURN_GOOD:
        insights.append(("[OK]",
            f"Monthly churn rate {churn:.1f}% is healthy "
            f"(benchmark <{TH_CHURN_GOOD}%). "
            f"Strong retention — continue investing in onboarding.", "OK"))
    elif churn <= TH_CHURN_BAD:
        insights.append(("[!!]",
            f"Monthly churn rate {churn:.1f}% is elevated "
            f"(benchmark <{TH_CHURN_GOOD}%). "
            f"Run exit surveys and identify top drop-off reasons.", "WARN"))
    else:
        insights.append(("[X]",
            f"Monthly churn rate {churn:.1f}% is critically high. "
            f"Immediate retention program needed — "
            f"this is directly eroding MRR.", "BAD"))

    # LTV:CAC
    ltv_cac = _v(kpi_s.get("avg_ltv_cac_ratio", 0))
    if ltv_cac >= TH_LTV_CAC:
        insights.append(("[OK]",
            f"LTV:CAC ratio {ltv_cac:.2f}x exceeds {TH_LTV_CAC}x benchmark. "
            f"Strong unit economics — customer acquisition is justified.", "OK"))
    elif ltv_cac > 0:
        insights.append(("[!!]",
            f"LTV:CAC ratio {ltv_cac:.2f}x is below {TH_LTV_CAC}x benchmark. "
            f"Reduce CAC or improve retention to boost LTV.", "WARN"))
    else:
        insights.append(("[!!]",
            f"LTV:CAC ratio could not be calculated — "
            f"verify marketing/commission data in OPEX.", "WARN"))

    # Gross Margin
    gm = _v(kpi_s.get("avg_gross_margin_pct", 0))
    if gm >= TH_GROSS_MARGIN:
        insights.append(("[OK]",
            f"Gross margin {gm:.1f}% exceeds {TH_GROSS_MARGIN}% SaaS benchmark. "
            f"Healthy product economics.", "OK"))
    elif gm >= 50:
        insights.append(("[!!]",
            f"Gross margin {gm:.1f}% is below {TH_GROSS_MARGIN}% benchmark. "
            f"Review COGS structure — hosting, support, and infrastructure costs.", "WARN"))
    else:
        insights.append(("[X]",
            f"Gross margin {gm:.1f}% is critically low. "
            f"COGS reduction must be prioritised before scaling.", "BAD"))

    # Net Margin
    nm = _v(kpi_s.get("avg_net_margin_pct", 0))
    if nm >= 10:
        insights.append(("[OK]",
            f"Net margin {nm:.1f}% is positive — "
            f"business is generating operating profit.", "OK"))
    elif nm >= 0:
        insights.append(("[!!]",
            f"Net margin {nm:.1f}% is near break-even. "
            f"Optimise OPEX before next growth push.", "WARN"))
    else:
        insights.append(("[X]",
            f"Net margin {nm:.1f}% is negative — "
            f"operating at a loss. Review OPEX spend urgently.", "BAD"))

    # CAC Payback
    payback = _v(kpi_s.get("avg_cac_payback_months", 0))
    if 0 < payback <= TH_PAYBACK:
        insights.append(("[OK]",
            f"CAC payback {payback:.1f} months is efficient "
            f"(<{TH_PAYBACK} months). "
            f"Business can sustainably reinvest in growth.", "OK"))
    elif payback > TH_PAYBACK:
        insights.append(("[!!]",
            f"CAC payback {payback:.1f} months is high. "
            f"Explore lower-cost channels — referral, content, "
            f"or product-led growth.", "WARN"))

    # MoM Growth
    mom = _v(kpi_s.get("avg_mom_growth_pct", 0))
    if mom >= 10:
        insights.append(("[OK]",
            f"Avg MoM revenue growth {mom:.1f}% is strong — "
            f"business is scaling well.", "OK"))
    elif mom >= 3:
        insights.append(("[!!]",
            f"Avg MoM revenue growth {mom:.1f}% is moderate. "
            f"Identify top-performing acquisition channels "
            f"and double down.", "WARN"))
    else:
        insights.append(("[X]",
            f"Avg MoM revenue growth {mom:.1f}% is low. "
            f"Re-evaluate GTM strategy and pipeline.", "BAD"))

    return insights


# ═══════════════════════════════════════════════════════════════
# PAGE SECTIONS
# ═══════════════════════════════════════════════════════════════

def build_cover(story, kpi_s):
    today = datetime.today().strftime("%d %B %Y")
    fy    = kpi_s.get("metric", "FY Summary")

    cover_data = [
        [Paragraph(COMPANY, S["cover_title"])],
        [Paragraph("SaaS Financial Executive Summary",
                   S["cover_sub"])],
        [Paragraph(str(fy), S["cover_sub"])],
        [Paragraph(f"Report Generated: {today}",
                   S["cover_date"])],
    ]
    cover = Table(cover_data, colWidths=[PAGE_W + 1.4*inch])
    cover.setStyle(TableStyle([
        ("BACKGROUND",    (0, 0), (-1, -1), C_DARK_BLUE),
        ("TOPPADDING",    (0, 0), (-1, -1), 20),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 20),
        ("LEFTPADDING",   (0, 0), (-1, -1), 24),
        ("RIGHTPADDING",  (0, 0), (-1, -1), 24),
    ]))
    story.append(cover)
    story.append(spacer(0.35))

    # Hero KPI cards — 2 rows of 3
    row1 = [
        ("TOTAL REVENUE",
         _fmt_cur(kpi_s.get("total_revenue", 0)), "OK"),
        ("PAID REVENUE",
         _fmt_cur(kpi_s.get("total_paid_revenue", 0)), "OK"),
        ("FINAL ARR",
         _fmt_cur(kpi_s.get("final_arr", 0)), "OK"),
    ]
    row2 = [
        ("FINAL NET MRR",
         _fmt_cur(kpi_s.get("final_net_mrr", 0)), "OK"),
        ("ACTIVE CUSTOMERS",
         f"{int(_v(kpi_s.get('final_end_customers', 0))):,}", "OK"),
        ("NEW CUSTOMERS",
         f"{int(_v(kpi_s.get('total_new_customers', 0))):,}", "OK"),
    ]
    story.append(kpi_card_row(row1))
    story.append(spacer(0.08))
    story.append(kpi_card_row(row2))
    story.append(spacer(0.2))

    # Confidentiality note
    story.append(Paragraph(
        "CONFIDENTIAL — For internal and investor use only.",
        ParagraphStyle("conf", fontSize=8, textColor=colors.gray,
                       fontName="Helvetica-Oblique",
                       alignment=TA_CENTER)
    ))


def build_kpi_scorecard(story, kpi_s, n):
    story.append(section_title(n, "KPI Scorecard"))
    story.append(hr())
    story.append(spacer(0.08))

    def flag(val, good_high, warn, bad):
        v = _v(val)
        if good_high:
            s = "OK" if v >= warn else ("WARN" if v >= bad else "BAD")
        else:
            s = "OK" if v <= warn else ("WARN" if v <= bad else "BAD")
        return flag_emoji(s)

    rows = [
        ["METRIC", "VALUE", "BENCHMARK", "STATUS"],
        ["Total Revenue",
         _fmt_cur(kpi_s.get("total_revenue", 0)), "—", ""],
        ["Final Net MRR",
         _fmt_cur(kpi_s.get("final_net_mrr", 0)), "—", ""],
        ["Final ARR",
         _fmt_cur(kpi_s.get("final_arr", 0)), "—", ""],
        ["Gross Margin %",
         _fmt_pct(kpi_s.get("avg_gross_margin_pct", 0)),
         f">{TH_GROSS_MARGIN}%",
         flag(kpi_s.get("avg_gross_margin_pct", 0),
              True, TH_GROSS_MARGIN, 50)],
        ["Net Margin %",
         _fmt_pct(kpi_s.get("avg_net_margin_pct", 0)),
         ">10%",
         flag(kpi_s.get("avg_net_margin_pct", 0), True, 10, 0)],
        ["Avg Monthly Churn Rate",
         _fmt_pct(kpi_s.get("avg_monthly_churn_rate_pct", 0)),
         f"<{TH_CHURN_GOOD}%",
         flag(kpi_s.get("avg_monthly_churn_rate_pct", 0),
              False, TH_CHURN_GOOD, TH_CHURN_BAD)],
        ["Avg Annual Churn Rate",
         _fmt_pct(kpi_s.get("avg_annual_churn_rate_pct", 0)),
         "<30%",
         flag(kpi_s.get("avg_annual_churn_rate_pct", 0),
              False, 30, 50)],
        ["LTV : CAC Ratio",
         _fmt_x(kpi_s.get("avg_ltv_cac_ratio", 0)),
         f">{TH_LTV_CAC}x",
         flag(kpi_s.get("avg_ltv_cac_ratio", 0),
              True, TH_LTV_CAC, 1)],
        ["CAC Payback",
         f"{_v(kpi_s.get('avg_cac_payback_months', 0)):.1f} months",
         f"<{TH_PAYBACK} months",
         flag(kpi_s.get("avg_cac_payback_months", 0),
              False, TH_PAYBACK, TH_PAYBACK * 2)],
        ["Avg LTV",
         _fmt_cur(kpi_s.get("avg_ltv", 0)), "—", ""],
        ["Avg CAC",
         _fmt_cur(kpi_s.get("avg_cac", 0)), "—", ""],
        ["Avg MoM Revenue Growth",
         _fmt_pct(kpi_s.get("avg_mom_growth_pct", 0)),
         ">5%",
         flag(kpi_s.get("avg_mom_growth_pct", 0), True, 5, 0)],
    ]

    t = make_table(rows, [3.2*inch, 1.7*inch, 1.4*inch, 0.8*inch])

    # Color STATUS column
    status_vals = [row[3] for row in rows[1:]]
    for i, sv in enumerate(status_vals, 1):
        if sv == "[OK]":
            bg = C_LIGHT_GREEN
        elif sv == "[!!]":
            bg = C_AMBER
        elif sv == "[X]":
            bg = C_LIGHT_RED
        else:
            continue
        t.setStyle(TableStyle([("BACKGROUND", (3, i), (3, i), bg)]))

    story.append(KeepTogether([t]))
    story.append(spacer(0.1))
    story.append(Paragraph(
        "Status: [OK] = Good  |  [!!] = Watch  |  [X] = Action Needed",
        S["small"]
    ))


def build_financial_summary(story, kpi_s, n):
    story.append(section_title(n, "Financial Summary"))
    story.append(hr())
    story.append(spacer(0.08))

    rows = [
        ["METRIC", "FY VALUE"],
        ["Total Revenue",         _fmt_cur(kpi_s.get("total_revenue", 0))],
        ["Total Paid Revenue",    _fmt_cur(kpi_s.get("total_paid_revenue", 0))],
        ["Total Partial Revenue", _fmt_cur(kpi_s.get("total_partial_revenue", 0))],
        ["Total Pending Revenue", _fmt_cur(kpi_s.get("total_pending_revenue", 0))],
        ["Total COGS",            _fmt_cur(kpi_s.get("total_cogs", 0))],
        ["Total OPEX",            _fmt_cur(kpi_s.get("total_opex", 0))],
        ["Total Gross Profit",    _fmt_cur(kpi_s.get("total_gross_profit", 0))],
        ["Total Operating Profit",_fmt_cur(kpi_s.get("total_operating_profit", 0))],
        ["Avg Gross Margin %",    _fmt_pct(kpi_s.get("avg_gross_margin_pct", 0))],
        ["Avg Net Margin %",      _fmt_pct(kpi_s.get("avg_net_margin_pct", 0))],
    ]

    t = make_table(rows, [3.5*inch, 3.6*inch])

    # Highlight profit rows
    profit_rows = {7: C_LIGHT_GREEN, 8: C_LIGHT_GREEN}  # Gross & Op profit
    pending_row = {4: C_AMBER}
    extra = []
    for ri, bg in {**profit_rows, **pending_row}.items():
        extra.append(("BACKGROUND", (0, ri), (-1, ri), bg))
    if extra:
        t.setStyle(TableStyle(extra))

    story.append(KeepTogether([t]))


def build_customer_summary(story, kpi_s, n):
    story.append(section_title(n, "Customer Summary"))
    story.append(hr())
    story.append(spacer(0.08))

    rows = [
        ["METRIC", "VALUE"],
        ["Final Active Customers",   f"{int(_v(kpi_s.get('final_end_customers', 0))):,}"],
        ["Total New Customers",      f"{int(_v(kpi_s.get('total_new_customers', 0))):,}"],
        ["Total Churned Customers",  f"{int(_v(kpi_s.get('total_churned_customers', 0))):,}"],
        ["Avg Monthly Churn Rate",   _fmt_pct(kpi_s.get("avg_monthly_churn_rate_pct", 0))],
        ["Avg Annual Churn Rate",    _fmt_pct(kpi_s.get("avg_annual_churn_rate_pct", 0))],
        ["Avg LTV",                  _fmt_cur(kpi_s.get("avg_ltv", 0))],
        ["Avg CAC",                  _fmt_cur(kpi_s.get("avg_cac", 0))],
        ["LTV : CAC Ratio",          _fmt_x(kpi_s.get("avg_ltv_cac_ratio", 0))],
        ["CAC Payback (months)",
         f"{_v(kpi_s.get('avg_cac_payback_months', 0)):.1f}"],
    ]

    t = make_table(rows, [3.5*inch, 3.6*inch])
    story.append(KeepTogether([t]))


def build_monthly_trend(story, df, n):
    story.append(section_title(n, "Monthly Performance Trend"))
    story.append(hr())
    story.append(spacer(0.08))

    # Last 12 months
    df_show = df.tail(12).reset_index(drop=True)

    rows = [["Month", "Revenue", "Net MRR", "Gross%",
             "Net%", "Churn%", "LTV:CAC", "New Custs"]]

    for _, row in df_show.iterrows():
        rows.append([
            str(row.get("month", "")),
            _fmt_cur(row.get("total_revenue", 0)),
            _fmt_cur(row.get("net_mrr", 0)),
            _fmt_pct(row.get("gross_margin_pct", 0)),
            _fmt_pct(row.get("net_margin_pct", 0)),
            _fmt_pct(row.get("churn_rate_pct", 0)),
            _fmt_x(row.get("ltv_cac_ratio", 0)),
            str(int(_v(row.get("new_customers", 0)))),
        ])

    col_w = [0.85*inch, 1.1*inch, 1.05*inch, 0.65*inch,
             0.65*inch, 0.65*inch, 0.75*inch, 0.7*inch]
    t = make_table(rows, col_w, fontsize=8)

    # Color churn column (col 5) and net margin (col 4)
    extra = []
    for ri in range(1, len(rows)):
        churn_val = _v(df_show.iloc[ri-1].get("churn_rate_pct", 0))
        nm_val    = _v(df_show.iloc[ri-1].get("net_margin_pct", 0))
        ltv_val   = _v(df_show.iloc[ri-1].get("ltv_cac_ratio",  0))

        if churn_val > TH_CHURN_BAD:
            extra.append(("BACKGROUND", (5, ri), (5, ri), C_LIGHT_RED))
        elif churn_val > TH_CHURN_GOOD:
            extra.append(("BACKGROUND", (5, ri), (5, ri), C_AMBER))
        else:
            extra.append(("BACKGROUND", (5, ri), (5, ri), C_LIGHT_GREEN))

        if nm_val < 0:
            extra.append(("BACKGROUND", (4, ri), (4, ri), C_LIGHT_RED))
        elif nm_val < 10:
            extra.append(("BACKGROUND", (4, ri), (4, ri), C_AMBER))

        if ltv_val >= TH_LTV_CAC:
            extra.append(("BACKGROUND", (6, ri), (6, ri), C_LIGHT_GREEN))
        elif ltv_val > 0:
            extra.append(("BACKGROUND", (6, ri), (6, ri), C_AMBER))

    if extra:
        t.setStyle(TableStyle(extra))

    story.append(KeepTogether([t]))
    story.append(spacer(0.08))
    story.append(Paragraph(
        "Color coding — Green: Healthy  |  Amber: Watch  |  Red: Action Needed",
        S["small"]
    ))


def build_unit_economics(story, df, kpi_s, n):
    story.append(section_title(n, "Unit Economics Detail"))
    story.append(hr())
    story.append(spacer(0.08))

    # FY summary box
    fy_rows = [
        ["UNIT ECONOMICS", "FY VALUE"],
        ["Avg LTV",
         _fmt_cur(kpi_s.get("avg_ltv", 0))],
        ["Avg CAC",
         _fmt_cur(kpi_s.get("avg_cac", 0))],
        ["LTV : CAC Ratio",
         _fmt_x(kpi_s.get("avg_ltv_cac_ratio", 0))],
        ["CAC Payback (months)",
         f"{_v(kpi_s.get('avg_cac_payback_months', 0)):.1f}"],
    ]
    t_fy = make_table(fy_rows, [3.5*inch, 3.6*inch], hdr_bg=C_TEAL)
    story.append(KeepTogether([t_fy]))
    story.append(spacer(0.12))

    # Monthly LTV/CAC
    story.append(Paragraph("Monthly LTV / CAC Breakdown", S["subsection"]))
    df_show = df.tail(12).reset_index(drop=True)
    rows = [["Month", "End Custs", "Net MRR",
             "LTV", "CAC", "LTV:CAC", "Payback (mo)"]]
    for _, row in df_show.iterrows():
        rows.append([
            str(row.get("month", "")),
            str(int(_v(row.get("end_customers", 0)))),
            _fmt_cur(row.get("net_mrr", 0)),
            _fmt_cur(row.get("ltv", 0)),
            _fmt_cur(row.get("cac", 0)),
            _fmt_x(row.get("ltv_cac_ratio", 0)),
            f"{_v(row.get('cac_payback_months', 0)):.1f}",
        ])
    col_w = [0.85*inch, 0.75*inch, 1.1*inch,
             1.05*inch, 1.05*inch, 0.8*inch, 0.9*inch]
    t = make_table(rows, col_w, fontsize=8)
    story.append(KeepTogether([t]))


def build_pl_summary(story, df, n):
    story.append(section_title(n, "P&L Summary"))
    story.append(hr())
    story.append(spacer(0.08))

    # Monthly P&L
    df_show = df.tail(12).reset_index(drop=True)
    rows = [["Month", "Revenue", "COGS", "Gross Profit",
             "OPEX", "Op. Profit", "Net Margin"]]
    for _, row in df_show.iterrows():
        rows.append([
            str(row.get("month", "")),
            _fmt_cur(row.get("total_revenue", 0)),
            _fmt_cur(row.get("total_cogs", 0)),
            _fmt_cur(row.get("gross_profit", 0)),
            _fmt_cur(row.get("total_opex", 0)),
            _fmt_cur(row.get("operating_profit", 0)),
            _fmt_pct(row.get("net_margin_pct", 0)),
        ])

    col_w = [0.8*inch, 1.05*inch, 1.0*inch, 1.1*inch,
             1.0*inch, 1.05*inch, 0.85*inch]
    t = make_table(rows, col_w, fontsize=8)

    # Color operating profit column
    extra = []
    for ri in range(1, len(rows)):
        op_val = _v(df_show.iloc[ri-1].get("operating_profit", 0))
        nm_val = _v(df_show.iloc[ri-1].get("net_margin_pct", 0))
        if op_val >= 0:
            extra.append(("BACKGROUND", (5, ri), (5, ri), C_LIGHT_GREEN))
        else:
            extra.append(("BACKGROUND", (5, ri), (5, ri), C_LIGHT_RED))
        if nm_val < 0:
            extra.append(("BACKGROUND", (6, ri), (6, ri), C_LIGHT_RED))
        elif nm_val >= 10:
            extra.append(("BACKGROUND", (6, ri), (6, ri), C_LIGHT_GREEN))
    if extra:
        t.setStyle(TableStyle(extra))

    story.append(KeepTogether([t]))


def build_insights(story, kpi_s, n):
    story.append(section_title(n, "Key Insights & Recommendations"))
    story.append(hr())
    story.append(spacer(0.08))

    for emoji_txt, text, status in generate_insights(kpi_s):
        story.append(insight_box(emoji_txt, text, status))
        story.append(spacer(0.05))


def build_cash_flow(story, df, n):
    story.append(section_title(n, "Cash Flow Overview"))
    story.append(hr())
    story.append(spacer(0.08))

    df_show = df.tail(12).reset_index(drop=True)
    rows = [["Month", "Net MRR", "Cash Balance",
             "Burn Rate", "Runway (mo)"]]
    for _, row in df_show.iterrows():
        rows.append([
            str(row.get("month", "")),
            _fmt_cur(row.get("net_mrr", 0)),
            _fmt_cur(row.get("cash_balance", 0)),
            _fmt_cur(row.get("burn_rate", 0)),
            f"{_v(row.get('runway_months', 0)):.1f}",
        ])

    col_w = [0.9*inch, 1.3*inch, 1.4*inch, 1.3*inch, 1.2*inch]
    t = make_table(rows, col_w, fontsize=8)

    # Color runway
    extra = []
    for ri in range(1, len(rows)):
        rw = _v(df_show.iloc[ri-1].get("runway_months", 0))
        if rw == 0:
            pass
        elif rw >= TH_RUNWAY_SAFE:
            extra.append(("BACKGROUND", (4, ri), (4, ri), C_LIGHT_GREEN))
        elif rw >= TH_RUNWAY_CRIT:
            extra.append(("BACKGROUND", (4, ri), (4, ri), C_AMBER))
        else:
            extra.append(("BACKGROUND", (4, ri), (4, ri), C_LIGHT_RED))
    if extra:
        t.setStyle(TableStyle(extra))

    story.append(KeepTogether([t]))
    story.append(spacer(0.08))
    story.append(Paragraph(
        "Note: Burn rate is calculated from cash flow outflow data. "
        "If cash flow file is unavailable, burn rate shows 0.",
        S["small"]
    ))


# ═══════════════════════════════════════════════════════════════
# FOOTER / HEADER on every page
# ═══════════════════════════════════════════════════════════════

def _on_page(canvas, doc):
    today = datetime.today().strftime("%d %b %Y")
    canvas.saveState()
    canvas.setFont("Helvetica", 7.5)
    canvas.setFillColor(colors.gray)
    w, h = A4
    # Footer
    canvas.drawCentredString(
        w / 2, 0.4 * inch,
        f"Confidential  |  {COMPANY}  |  Generated {today}  |  "
        f"Page {doc.page}"
    )
    # Top-right watermark
    canvas.setFillColor(colors.HexColor("#EEEEEE"))
    canvas.setFont("Helvetica-Bold", 7)
    canvas.drawRightString(w - 0.7*inch, h - 0.35*inch, COMPANY.upper())
    canvas.restoreState()


# ═══════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════

def build_pdf_report(df_monthly: pd.DataFrame,
                     df_summary: pd.DataFrame,
                     output_path: str = None):

    kpi_s = df_summary.iloc[0] if not df_summary.empty else pd.Series()

    if output_path is None:
        out_fname = config.get("output", {}).get(
            "pdf", str(REPORT_DIR / "kpi_report.pdf"))
        output_path = out_fname

    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        leftMargin=0.7 * inch, rightMargin=0.7 * inch,
        topMargin=0.6 * inch,  bottomMargin=0.7 * inch,
        title=f"{COMPANY} — Financial Executive Summary",
        author=COMPANY,
    )

    story = []

    # ── Page 1: Cover + KPI Scorecard ─────────────────────────
    build_cover(story, kpi_s)
    story.append(PageBreak())

    build_kpi_scorecard(story, kpi_s, 1)
    story.append(spacer(0.2))
    build_financial_summary(story, kpi_s, 2)
    story.append(PageBreak())

    # ── Page 2: Customer + Monthly Trend ──────────────────────
    build_customer_summary(story, kpi_s, 3)
    story.append(spacer(0.2))
    build_monthly_trend(story, df_monthly, 4)
    story.append(PageBreak())

    # ── Page 3: Unit Economics + P&L ──────────────────────────
    build_unit_economics(story, df_monthly, kpi_s, 5)
    story.append(spacer(0.2))
    build_pl_summary(story, df_monthly, 6)
    story.append(PageBreak())

    # ── Page 4: Cash Flow + Insights ──────────────────────────
    build_cash_flow(story, df_monthly, 7)
    story.append(spacer(0.2))
    build_insights(story, kpi_s, 8)

    # ── Footer ─────────────────────────────────────────────────
    story.append(spacer(0.3))
    story.append(HRFlowable(width="100%", thickness=0.5,
                             color=colors.gray))
    story.append(Paragraph(
        f"This report is auto-generated from KPI data. "
        f"All figures are in Indian Rupees (INR) unless stated otherwise.",
        S["footer"]
    ))

    doc.build(story, onFirstPage=_on_page, onLaterPages=_on_page)
    print(f"\n  PDF saved: {output_path}")
    return output_path


# ── Standalone run ─────────────────────────────────────────────
if __name__ == "__main__":
    import sys
    sys.path.insert(0, str(ROOT_DIR))

    monthly_path = KPI_DIR / "kpi_monthly.csv"
    summary_path = KPI_DIR / "kpi_summary.csv"

    if not monthly_path.exists():
        print(f"  kpi_monthly.csv nahi mili — pehle kpi.py chalaao")
        sys.exit(1)
    if not summary_path.exists():
        print(f"  kpi_summary.csv nahi mili — pehle kpi.py chalaao")
        sys.exit(1)

    df_monthly = pd.read_csv(monthly_path)
    df_summary = pd.read_csv(summary_path)

    print(f"\n{'='*55}")
    print(f"  PDF REPORT GENERATOR")
    print(f"  Company : {COMPANY}")
    print(f"  Months  : {len(df_monthly)}")
    print(f"{'='*55}\n")

    build_pdf_report(df_monthly, df_summary)