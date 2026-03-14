"""
pdf_report.py
Investor-ready PDF Executive Summary generator
"""

import json
import pandas as pd
from reportlab.lib.pagesizes import letter
from reportlab.lib.units import inch
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import (SimpleDocTemplate, Paragraph, 
                                 Spacer, Table, TableStyle, 
                                 HRFlowable)
from reportlab.lib.enums import TA_CENTER, TA_LEFT

# ── Config ────────────────────────────────────────────────────
with open("config.json", "r") as f:
    config = json.load(f)

# ── Colors ────────────────────────────────────────────────────
DARK_BLUE  = colors.HexColor("#1B2A4A")
MID_BLUE   = colors.HexColor("#2E5090")
LIGHT_BLUE = colors.HexColor("#D6E4F7")
GREEN      = colors.HexColor("#1A7A4A")
RED        = colors.HexColor("#C0392B")
ORANGE     = colors.HexColor("#E67E22")
GRAY       = colors.HexColor("#F5F7FA")
WHITE      = colors.white


# ─────────────────────────────────────────────────────────────
# STYLES
# ─────────────────────────────────────────────────────────────

def get_styles():
    return {
        "title": ParagraphStyle(
            "title", fontSize=26, textColor=WHITE,
            fontName="Helvetica-Bold",
            alignment=TA_CENTER, spaceAfter=4
        ),
        "subtitle": ParagraphStyle(
            "subtitle", fontSize=12, textColor=LIGHT_BLUE,
            fontName="Helvetica",
            alignment=TA_CENTER, spaceAfter=4
        ),
        "section": ParagraphStyle(
            "section", fontSize=12, textColor=DARK_BLUE,
            fontName="Helvetica-Bold",
            spaceBefore=14, spaceAfter=6
        ),
        "body": ParagraphStyle(
            "body", fontSize=10, textColor=colors.black,
            fontName="Helvetica",
            spaceAfter=6, leading=14
        ),
        "insight": ParagraphStyle(
            "insight", fontSize=10, textColor=DARK_BLUE,
            fontName="Helvetica",
            leftIndent=10, spaceAfter=4, leading=14
        ),
        "footer": ParagraphStyle(
            "footer", fontSize=8, textColor=colors.gray,
            fontName="Helvetica", alignment=TA_CENTER
        ),
    }


# ─────────────────────────────────────────────────────────────
# HELPER — Insight box
# ─────────────────────────────────────────────────────────────

def insight_box(emoji, text, good=True):
    bg     = colors.HexColor("#D5F0E1") if good else (
             colors.HexColor("#FAE5D3") if emoji == "⚠️" 
             else colors.HexColor("#FADBD8"))
    border = GREEN if good else (ORANGE if emoji == "⚠️" else RED)

    data = [[f"{emoji}  {text}"]]
    t = Table(data, colWidths=[6.5*inch])
    t.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(0,0), bg),
        ("TEXTCOLOR",     (0,0),(0,0), DARK_BLUE),
        ("FONTNAME",      (0,0),(0,0), "Helvetica"),
        ("FONTSIZE",      (0,0),(0,0), 10),
        ("TOPPADDING",    (0,0),(0,0), 8),
        ("BOTTOMPADDING", (0,0),(0,0), 8),
        ("LEFTPADDING",   (0,0),(0,0), 12),
        ("LINEBELOW",     (0,0),(0,0), 0, WHITE),
        ("BOX",           (0,0),(0,0), 1, border),
    ]))
    return t


# ─────────────────────────────────────────────────────────────
# HELPER — Section table
# ─────────────────────────────────────────────────────────────

def make_table(data, col_widths, header_bg=DARK_BLUE):
    t = Table(data, colWidths=col_widths)
    style = [
        # Header row
        ("BACKGROUND",    (0,0),(-1,0), header_bg),
        ("TEXTCOLOR",     (0,0),(-1,0), WHITE),
        ("FONTNAME",      (0,0),(-1,0), "Helvetica-Bold"),
        ("FONTSIZE",      (0,0),(-1,0), 10),
        # Data rows
        ("FONTNAME",      (0,1),(-1,-1), "Helvetica"),
        ("FONTSIZE",      (0,1),(-1,-1), 10),
        ("ROWBACKGROUNDS",(0,1),(-1,-1), [GRAY, WHITE]),
        ("GRID",          (0,0),(-1,-1), 0.5,
         colors.HexColor("#CCCCCC")),
        ("TOPPADDING",    (0,0),(-1,-1), 6),
        ("BOTTOMPADDING", (0,0),(-1,-1), 6),
        ("LEFTPADDING",   (0,0),(-1,-1), 8),
        ("ALIGN",         (1,0),(-1,-1), "CENTER"),
    ]
    t.setStyle(TableStyle(style))
    return t


# ─────────────────────────────────────────────────────────────
# AUTO INSIGHTS
# ─────────────────────────────────────────────────────────────

def generate_insights(summary):
    insights = []
    th = config["thresholds"]

    # Churn
    churn = summary["churn_rate"]
    if churn <= th["churn_rate_healthy"]:
        insights.append(("✅", 
            f"Churn rate {churn:.1f}% is healthy "
            f"(benchmark <{th['churn_rate_healthy']}%). "
            f"Strong retention — keep investing in onboarding.",
            True))
    elif churn <= th["churn_rate_critical"]:
        insights.append(("⚠️",
            f"Churn rate {churn:.1f}% is elevated "
            f"(benchmark <{th['churn_rate_healthy']}%). "
            f"Run exit surveys — identify top drop-off reasons.",
            False))
    else:
        insights.append(("🚨",
            f"Churn rate {churn:.1f}% is critically high. "
            f"Immediate retention program needed — "
            f"this is directly eroding MRR.",
            False))

    # LTV:CAC
    ltv_cac = summary["ltv_cac_ratio"]
    if ltv_cac >= th["ltv_cac_healthy"]:
        insights.append(("✅",
            f"LTV:CAC ratio of {ltv_cac:.1f}x exceeds "
            f"the {th['ltv_cac_healthy']}x benchmark. "
            f"Strong unit economics — acquisition is justified.",
            True))
    else:
        insights.append(("⚠️",
            f"LTV:CAC ratio of {ltv_cac:.1f}x is below "
            f"{th['ltv_cac_healthy']}x benchmark. "
            f"Reduce CAC or improve retention to boost LTV.",
            False))

    # Runway
    runway = summary["runway_months"]
    if runway >= th["runway_months_safe"]:
        insights.append(("✅",
            f"Cash runway of {runway:.1f} months is safe "
            f"(>{th['runway_months_safe']} months). "
            f"Sufficient time to hit next milestone.",
            True))
    elif runway >= th["runway_months_critical"]:
        insights.append(("⚠️",
            f"Runway of {runway:.1f} months needs attention. "
            f"Start fundraising conversations now — "
            f"don't wait until critical.",
            False))
    else:
        insights.append(("🚨",
            f"Runway of {runway:.1f} months is critical "
            f"(<{th['runway_months_critical']} months). "
            f"Immediate action needed — cut burn or raise capital.",
            False))

    # CAC Payback
    payback = summary["cac_payback_months"]
    if payback <= th["cac_payback_months"]:
        insights.append(("✅",
            f"CAC payback of {payback:.1f} months is efficient "
            f"(<{th['cac_payback_months']} months). "
            f"Business can sustainably reinvest in growth.",
            True))
    else:
        insights.append(("⚠️",
            f"CAC payback of {payback:.1f} months is high. "
            f"Explore lower-cost channels — "
            f"referral, content, or product-led growth.",
            False))

    # Rule of 40
    r40 = summary["rule_of_40"]
    if r40 >= 40:
        insights.append(("✅",
            f"Rule of 40 score of {r40:.0f} meets "
            f"the investor benchmark (>40). "
            f"Good balance of growth and profitability.",
            True))
    else:
        insights.append(("⚠️",
            f"Rule of 40 score of {r40:.0f} is below 40. "
            f"Improve growth rate or reduce burn "
            f"before Series A conversations.",
            False))

    return insights


# ─────────────────────────────────────────────────────────────
# BUILD PDF
# ─────────────────────────────────────────────────────────────

def build_pdf_report(summary):
    path   = config["output"]["pdf"]
    styles = get_styles()
    story  = []

    doc = SimpleDocTemplate(
        path, pagesize=letter,
        leftMargin=0.75*inch, rightMargin=0.75*inch,
        topMargin=0.5*inch,   bottomMargin=0.75*inch
    )

    # ── COVER ─────────────────────────────────────────────────
    cover_data = [
        [Paragraph(summary["company"], styles["title"])],
        [Paragraph("SaaS Financial Executive Summary",
                   styles["subtitle"])],
        [Paragraph(f"Analysis Date: {summary['analysis_date']}",
                   styles["subtitle"])],
    ]
    cover = Table(cover_data, colWidths=[7*inch])
    cover.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(-1,-1), DARK_BLUE),
        ("ROWBACKGROUNDS",(0,0),(-1,-1), [DARK_BLUE]),
        ("TOPPADDING",    (0,0),(-1,-1), 18),
        ("BOTTOMPADDING", (0,0),(-1,-1), 18),
        ("LEFTPADDING",   (0,0),(-1,-1), 20),
    ]))
    story.append(cover)
    story.append(Spacer(1, 0.3*inch))

    # ── KPI SCORECARD ─────────────────────────────────────────
    kpi_data = [
        ["METRIC", "VALUE", "BENCHMARK", "STATUS"],
        ["Total MRR",
         f"${summary['total_mrr']:,.0f}", "—", ""],
        ["Total ARR",
         f"${summary['total_arr']:,.0f}", "—", ""],
        ["Monthly Churn Rate",
         f"{summary['churn_rate']:.1f}%",
         f"<{config['thresholds']['churn_rate_healthy']}%",
         summary['flags']['churn']],
        ["LTV : CAC Ratio",
         f"{summary['ltv_cac_ratio']:.1f}x",
         f">{config['thresholds']['ltv_cac_healthy']}x",
         summary['flags']['ltv_cac']],
        ["CAC Payback",
         f"{summary['cac_payback_months']:.1f} months",
         f"<{config['thresholds']['cac_payback_months']} months",
         "✅" if summary['cac_payback_months'] 
                <= config['thresholds']['cac_payback_months'] 
                else "⚠️"],
        ["Cash Runway",
         f"{summary['runway_months']:.1f} months",
         f">{config['thresholds']['runway_months_safe']} months",
         summary['flags']['runway']],
        ["Rule of 40",
         f"{summary['rule_of_40']:.1f}",
         ">40",
         summary['flags']['rule_of_40']],
        ["NPS Score",
         str(summary['nps_score']),
         ">50", "✅" if summary['nps_score'] >= 50
                else ("⚠️" if summary['nps_score'] >= 0
                else "🚨")],
        ["Gross Margin",
         f"{summary['gross_margin_pct']:.0f}%",
         ">70%",
         "✅" if summary['gross_margin_pct'] >= 70 else "⚠️"],
    ]

    story.append(Paragraph("1.  KPI Scorecard",
                            styles["section"]))
    story.append(HRFlowable(width="100%", thickness=1,
                             color=DARK_BLUE))
    story.append(Spacer(1, 0.1*inch))
    story.append(make_table(kpi_data,
                            [2.5*inch,1.5*inch,
                             1.8*inch,0.7*inch]))
    story.append(Spacer(1, 0.2*inch))

    # ── FINANCIAL SUMMARY ─────────────────────────────────────
    story.append(Paragraph("2.  Financial Summary",
                            styles["section"]))
    story.append(HRFlowable(width="100%", thickness=1,
                             color=DARK_BLUE))
    story.append(Spacer(1, 0.1*inch))

    fin_data = [
        ["METRIC", "VALUE"],
        ["Total Revenue",
         f"${summary['total_revenue']:,.0f}"],
        ["Avg Monthly Burn",
         f"${summary['avg_monthly_burn']:,.0f}"],
        ["Latest Cash Balance",
         f"${summary['latest_cash']:,.0f}"],
        ["Total Assets",
         f"${summary['total_assets']:,.0f}"],
        ["Total Liabilities",
         f"${summary['total_liabilities']:,.0f}"],
        ["Total Equity",
         f"${summary['total_equity']:,.0f}"],
        ["Working Capital",
         f"${summary['working_capital']:,.0f}"],
        ["Debt to Equity",
         f"{summary['debt_to_equity']:.2f}"],
    ]
    story.append(make_table(fin_data,
                            [3.5*inch, 3*inch]))
    story.append(Spacer(1, 0.2*inch))

    # ── CUSTOMER SUMMARY ──────────────────────────────────────
    story.append(Paragraph("3.  Customer Summary",
                            styles["section"]))
    story.append(HRFlowable(width="100%", thickness=1,
                             color=DARK_BLUE))
    story.append(Spacer(1, 0.1*inch))

    cust_data = [
        ["METRIC", "VALUE"],
        ["Total Customers",
         str(summary['total_customers'])],
        ["Active Customers",
         str(summary['active_customers'])],
        ["Trial Customers",
         str(summary['trial_customers'])],
        ["Churned Customers",
         str(summary['churned_customers'])],
        ["Avg MRR / Customer",
         f"${summary['avg_mrr']:,.0f}"],
        ["Avg LTV",
         f"${summary['avg_ltv']:,.0f}"],
        ["Avg CAC",
         f"${summary['avg_cac']:,.0f}"],
    ]
    story.append(make_table(cust_data,
                            [3.5*inch, 3*inch]))
    story.append(Spacer(1, 0.2*inch))

    # ── INSIGHTS ──────────────────────────────────────────────
    story.append(Paragraph("4.  Key Insights & Recommendations",
                            styles["section"]))
    story.append(HRFlowable(width="100%", thickness=1,
                             color=DARK_BLUE))
    story.append(Spacer(1, 0.1*inch))

    for emoji, text, is_good in generate_insights(summary):
        story.append(insight_box(emoji, text, is_good))
        story.append(Spacer(1, 0.06*inch))

    # ── FOOTER ────────────────────────────────────────────────
    story.append(Spacer(1, 0.3*inch))
    story.append(HRFlowable(width="100%", thickness=0.5,
                             color=colors.gray))
    story.append(Paragraph(
        f"Confidential  |  {summary['company']}  |  "
        f"Generated on {summary['analysis_date']}  |  "
        f"SaaS Financial Reporting System",
        styles["footer"]
    ))

    doc.build(story)
    print(f"  ✅ PDF saved: {path}")


# ─────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys
    import os
    sys.path.insert(0, os.path.abspath(
        os.path.join(os.path.dirname(__file__), '..')
    ))
    from engine.kpi import run_all as kpi_run

    summary, _ = kpi_run()
    build_pdf_report(summary)