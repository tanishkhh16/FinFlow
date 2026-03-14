"""
excel_report.py
Professional multi-tab Excel report generator
"""

import json
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import (Font, PatternFill, Alignment, 
                              Border, Side)
from openpyxl.utils import get_column_letter

# ── Config ────────────────────────────────────────────────────
with open("config.json", "r") as f:
    config = json.load(f)

# ── Colors ────────────────────────────────────────────────────
DARK_BLUE  = "1B2A4A"
MID_BLUE   = "2E5090"
LIGHT_BLUE = "D6E4F7"
GREEN      = "1A7A4A"
LIGHT_GREEN= "E8F5E9"
RED        = "C0392B"
LIGHT_RED  = "FADBD8"
ORANGE     = "E67E22"
YELLOW     = "FFF9C4"
WHITE      = "FFFFFF"
GRAY       = "F5F7FA"
DARK_GRAY  = "455A64"

# ── Border style ──────────────────────────────────────────────
def thin_border():
    thin = Side(style="thin", color="CCCCCC")
    return Border(left=thin, right=thin, 
                  top=thin, bottom=thin)

# ── Helper functions ──────────────────────────────────────────
def set_cell(ws, row, col, value="", 
             bold=False, size=10, 
             color="000000", bg=None,
             align="left", border=False,
             num_format=None, italic=False):
    
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(name="Arial", bold=bold, 
                       size=size, color=color,
                       italic=italic)
    c.alignment = Alignment(horizontal=align, 
                            vertical="center",
                            wrap_text=False)
    if bg:
        c.fill = PatternFill("solid", start_color=bg)
    if border:
        c.border = thin_border()
    if num_format:
        c.number_format = num_format
    return c

def merge_cell(ws, r1, c1, r2, c2, value="",
               bold=False, size=11,
               color=WHITE, bg=DARK_BLUE,
               align="center"):
    ws.merge_cells(start_row=r1, start_column=c1,
                   end_row=r2,   end_column=c2)
    c = ws.cell(row=r1, column=c1, value=value)
    c.font      = Font(name="Arial", bold=bold, 
                       size=size, color=color)
    c.fill      = PatternFill("solid", start_color=bg)
    c.alignment = Alignment(horizontal=align, 
                            vertical="center")
    return c

def col_width(ws, col, width):
    ws.column_dimensions[get_column_letter(col)].width = width

def row_height(ws, row, height):
    ws.row_dimensions[row].height = height

def health_color(flag):
    if flag == "✅": return GREEN
    if flag == "⚠️": return ORANGE
    return RED


# ═════════════════════════════════════════════════════════════
# TAB 1 — EXECUTIVE DASHBOARD
# ═════════════════════════════════════════════════════════════

def build_dashboard(wb, summary):
    ws = wb.active
    ws.title = "Dashboard"
    ws.sheet_view.showGridLines = False

    # ── Title bar ─────────────────────────────────────────────
    row_height(ws, 1, 45)
    merge_cell(ws, 1, 1, 1, 10,
               value=f"{summary['company']}  |  Financial Dashboard  |  {summary['analysis_date']}",
               bold=True, size=16, bg=DARK_BLUE, color=WHITE)

    # ── Section header ────────────────────────────────────────
    row_height(ws, 2, 8)
    row_height(ws, 3, 25)
    merge_cell(ws, 3, 1, 3, 10,
               value="KEY PERFORMANCE INDICATORS",
               bold=True, size=11, bg=MID_BLUE, color=WHITE)

    # ── KPI Cards (row 4-7) ───────────────────────────────────
    kpi = [
        ("TOTAL MRR",    f"${summary['total_mrr']:,.0f}",    GREEN,    summary['flags']['ltv_cac']),
        ("TOTAL ARR",    f"${summary['total_arr']:,.0f}",    MID_BLUE, ""),
        ("ACTIVE CUSTOMERS", f"{summary['active_customers']}",   MID_BLUE, ""),
        ("CHURN RATE",   f"{summary['churn_rate']:.1f}%",    RED,      summary['flags']['churn']),
        ("LTV : CAC",    f"{summary['ltv_cac_ratio']:.1f}x", GREEN,    summary['flags']['ltv_cac']),
    ]

    row_height(ws, 4, 18)
    row_height(ws, 5, 36)
    row_height(ws, 6, 18)
    row_height(ws, 7, 8)

    col = 1
    for label, value, bg, flag in kpi:
        merge_cell(ws, 4, col, 4, col+1, value=label,
                   bold=True, size=8, bg=bg, color=WHITE)
        merge_cell(ws, 5, col, 5, col+1, value=value,
                   bold=True, size=18, bg=bg, color=WHITE)
        merge_cell(ws, 6, col, 6, col+1, value=flag,
                   bold=False, size=10, bg=bg, color=WHITE)
        col += 2

    # ── Second KPI row ────────────────────────────────────────
    row_height(ws, 8, 8)
    merge_cell(ws, 9, 1, 9, 10,
               value="FINANCIAL HEALTH METRICS",
               bold=True, size=11, bg=MID_BLUE, color=WHITE)
    row_height(ws, 9, 25)

    metrics = [
        ("Avg MRR / Customer",   f"${summary['avg_mrr']:,.0f}"),
        ("Avg LTV",              f"${summary['avg_ltv']:,.0f}"),
        ("Avg CAC",              f"${summary['avg_cac']:,.0f}"),
        ("CAC Payback",          f"{summary['cac_payback_months']:.1f} months"),
        ("NPS Score",            str(summary['nps_score'])),
        ("Rule of 40",           f"{summary['rule_of_40']:.1f}"),
        ("Runway",               f"{summary['runway_months']:.1f} months"),
        ("Gross Margin",         f"{summary['gross_margin_pct']:.0f}%"),
        ("Total Revenue",        f"${summary['total_revenue']:,.0f}"),
        ("Avg Monthly Burn",     f"${summary['avg_monthly_burn']:,.0f}"),
        ("Working Capital",      f"${summary['working_capital']:,.0f}"),
        ("Debt to Equity",       f"{summary['debt_to_equity']:.2f}"),
    ]

    r = 10
    for i, (label, val) in enumerate(metrics):
        bg = GRAY if i % 2 == 0 else WHITE
        merge_cell(ws, r, 1, r, 5, value=label,
                   bold=True, size=10,
                   bg=bg, color="1B2A4A", align="left")
        merge_cell(ws, r, 6, r, 10, value=val,
                   bold=False, size=10,
                   bg=bg, color="000000", align="center")
        row_height(ws, r, 22)
        r += 1

    # ── MRR by Plan ───────────────────────────────────────────
    r += 1
    merge_cell(ws, r, 1, r, 10,
               value="MRR BREAKDOWN BY PLAN",
               bold=True, size=11, bg=MID_BLUE, color=WHITE)
    row_height(ws, r, 25)
    r += 1

    # Headers
    for ci, h in enumerate(["Plan", "MRR ($)", "% of Total"], 1):
        set_cell(ws, r, ci, h, bold=True, bg=LIGHT_BLUE,
                 color=DARK_BLUE, align="center", border=True)
    row_height(ws, r, 22)
    r += 1

    total_mrr = sum(summary['mrr_by_plan'].values())
    for i, (plan, mrr) in enumerate(
        sorted(summary['mrr_by_plan'].items(), 
               key=lambda x: x[1], reverse=True)):
        bg = GRAY if i % 2 == 0 else WHITE
        pct = mrr/total_mrr*100 if total_mrr else 0
        set_cell(ws, r, 1, plan,           bg=bg, bold=True,  border=True)
        set_cell(ws, r, 2, round(mrr,2),   bg=bg, align="center",
                 border=True, num_format='$#,##0')
        set_cell(ws, r, 3, round(pct,1),   bg=bg, align="center",
                 border=True, num_format='0.0"%"')
        row_height(ws, r, 20)
        r += 1

    # Column widths
    for c, w in [(1,20),(2,16),(3,16),(4,14),(5,14),
                 (6,16),(7,14),(8,14),(9,14),(10,14)]:
        col_width(ws, c, w)


# ═════════════════════════════════════════════════════════════
# TAB 2 — P&L STATEMENT
# ═════════════════════════════════════════════════════════════

def build_pl(wb, summary, df_revenue, df_expenses):
    ws = wb.create_sheet("P&L Statement")
    ws.sheet_view.showGridLines = False

    # Title
    row_height(ws, 1, 40)
    merge_cell(ws, 1, 1, 1, 8,
               value=f"{summary['company']}  |  Profit & Loss Statement",
               bold=True, size=14, bg=DARK_BLUE, color=WHITE)

    # Headers
    row_height(ws, 2, 8)
    row_height(ws, 3, 25)

    df_rev = df_revenue.copy()
    df_rev["month"] = pd.to_datetime(df_rev["month"], errors="coerce")
    df_rev = df_rev.sort_values("month")

    months = df_rev["month"].dt.strftime("%b %Y").tolist()[-6:]

    set_cell(ws, 3, 1, "Line Item", bold=True,
             bg=DARK_BLUE, color=WHITE, size=11)
    for i, m in enumerate(months, 2):
        set_cell(ws, 3, i, m, bold=True,
                 bg=DARK_BLUE, color=WHITE,
                 size=10, align="center")

    # Revenue section
    r = 4
    merge_cell(ws, r, 1, r, len(months)+1,
               value="REVENUE", bold=True, size=11,
               bg=MID_BLUE, color=WHITE, align="left")
    row_height(ws, r, 25)
    r += 1

    rev_rows = [
        ("New MRR",          "new_mrr"),
        ("Churned MRR",      "churned_mrr"),
        ("Net MRR",          "net_mrr"),
        ("Professional Svcs","professional_services"),
        ("Total Revenue",    "total_revenue"),
    ]

    for label, col_name in rev_rows:
        is_total = label == "Total Revenue"
        bg = LIGHT_BLUE if is_total else (GRAY if r%2==0 else WHITE)
        set_cell(ws, r, 1, label,
                 bold=is_total, bg=bg, border=True)

        last_6 = df_rev.tail(6)
        for i, (_, row_data) in enumerate(last_6.iterrows(), 2):
            if col_name in df_rev.columns:
                val = pd.to_numeric(row_data.get(col_name, 0),
                                    errors="coerce")
                val = 0 if pd.isna(val) else val
            else:
                val = 0
            set_cell(ws, r, i, round(val,2),
                     bold=is_total, bg=bg,
                     align="center", border=True,
                     num_format='$#,##0')
        row_height(ws, r, 20)
        r += 1

    # Expenses section
    r += 1
    merge_cell(ws, r, 1, r, len(months)+1,
               value="EXPENSES", bold=True, size=11,
               bg=MID_BLUE, color=WHITE, align="left")
    row_height(ws, r, 25)
    r += 1

    df_exp = df_expenses.copy()
    df_exp["month"]  = pd.to_datetime(df_exp["month"], errors="coerce")
    df_exp["amount"] = pd.to_numeric(df_exp["amount"], errors="coerce")

    last_6_months = df_rev["month"].tail(6).tolist()

    categories = df_exp["category"].unique()
    for cat in categories:
        cat_data = df_exp[df_exp["category"] == cat]
        bg = GRAY if r%2==0 else WHITE
        set_cell(ws, r, 1, cat, bg=bg, border=True)
        for i, month in enumerate(last_6_months, 2):
            month_data = cat_data[
                cat_data["month"].dt.to_period("M") ==
                pd.Period(month, "M")
            ]
            val = month_data["amount"].sum()
            set_cell(ws, r, i, round(val,2),
                     bg=bg, align="center",
                     border=True, num_format='$#,##0')
        row_height(ws, r, 20)
        r += 1

    # Total Expenses row
    r += 1
    merge_cell(ws, r, 1, r, 1,
               value="Total Expenses", bold=True,
               bg=LIGHT_RED, color="000000", align="left")
    for i, month in enumerate(last_6_months, 2):
        month_exp = df_exp[
            df_exp["month"].dt.to_period("M") ==
            pd.Period(month, "M")
        ]["amount"].sum()
        set_cell(ws, r, i, round(month_exp,2),
                 bold=True, bg=LIGHT_RED,
                 align="center", border=True,
                 num_format='$#,##0')
    row_height(ws, r, 22)

    # Column widths
    col_width(ws, 1, 24)
    for c in range(2, len(months)+2):
        col_width(ws, c, 14)


# ═════════════════════════════════════════════════════════════
# TAB 3 — CUSTOMER ANALYSIS
# ═════════════════════════════════════════════════════════════

def build_customers(wb, summary, df_customers):
    ws = wb.create_sheet("Customer Analysis")
    ws.sheet_view.showGridLines = False

    row_height(ws, 1, 40)
    merge_cell(ws, 1, 1, 1, 8,
               value=f"{summary['company']}  |  Customer Analysis",
               bold=True, size=14, bg=DARK_BLUE, color=WHITE)

    # ── Status breakdown ──────────────────────────────────────
    r = 3
    merge_cell(ws, r, 1, r, 4,
               value="CUSTOMER STATUS", bold=True,
               size=11, bg=MID_BLUE, color=WHITE)
    row_height(ws, r, 25)
    r += 1

    for h, c in zip(["Status","Count","% of Total"], range(1,4)):
        set_cell(ws, r, c, h, bold=True,
                 bg=LIGHT_BLUE, color=DARK_BLUE,
                 align="center", border=True)
    row_height(ws, r, 22)
    r += 1

    total = sum(summary['status_counts'].values())
    for i, (status, count) in enumerate(
            summary['status_counts'].items()):
        bg = GRAY if i%2==0 else WHITE
        pct = count/total*100 if total else 0
        set_cell(ws, r, 1, status,      bg=bg, border=True)
        set_cell(ws, r, 2, count,       bg=bg, align="center", border=True)
        set_cell(ws, r, 3, round(pct,1),bg=bg, align="center",
                 border=True, num_format='0.0"%"')
        row_height(ws, r, 20)
        r += 1

    # ── Plan breakdown ────────────────────────────────────────
    r += 2
    merge_cell(ws, r, 1, r, 6,
               value="PLAN ANALYSIS", bold=True,
               size=11, bg=MID_BLUE, color=WHITE)
    row_height(ws, r, 25)
    r += 1

    hdrs = ["Plan","Active","Churned",
            "Churn Rate","Avg MRR","Avg LTV"]
    for i, h in enumerate(hdrs, 1):
        set_cell(ws, r, i, h, bold=True,
                 bg=LIGHT_BLUE, color=DARK_BLUE,
                 align="center", border=True)
    row_height(ws, r, 22)
    r += 1

    df_c = df_customers.copy()
    df_c["mrr"] = pd.to_numeric(df_c["mrr"], errors="coerce")
    df_c["ltv"] = pd.to_numeric(df_c["ltv"], errors="coerce") \
                  if "ltv" in df_c.columns else df_c["mrr"] * 12

    for i, (plan, grp) in enumerate(df_c.groupby("plan")):
        bg = GRAY if i%2==0 else WHITE
        active_n  = (grp["status"]=="Active").sum()
        churned_n = (grp["status"]=="Churned").sum()
        total_n   = active_n + churned_n
        churn_pct = churned_n/total_n*100 if total_n else 0
        avg_mrr   = grp[grp["status"]=="Active"]["mrr"].mean()
        avg_ltv   = grp["ltv"].mean() if "ltv" in grp.columns else 0

        vals = [plan, active_n, churned_n,
                round(churn_pct,1),
                round(avg_mrr,0) if not pd.isna(avg_mrr) else 0,
                round(avg_ltv,0) if not pd.isna(avg_ltv) else 0]
        fmts = [None,None,None,'0.0"%"','$#,##0','$#,##0']

        for ci, (v, f) in enumerate(zip(vals,fmts), 1):
            set_cell(ws, r, ci, v, bg=bg,
                     align="center" if ci>1 else "left",
                     border=True, num_format=f)
        row_height(ws, r, 20)
        r += 1

    # ── Top countries ─────────────────────────────────────────
    r += 2
    merge_cell(ws, r, 1, r, 4,
               value="TOP COUNTRIES", bold=True,
               size=11, bg=MID_BLUE, color=WHITE)
    row_height(ws, r, 25)
    r += 1

    for h, c in zip(["Country","Customers","% of Total"],
                    range(1,4)):
        set_cell(ws, r, c, h, bold=True,
                 bg=LIGHT_BLUE, color=DARK_BLUE,
                 align="center", border=True)
    row_height(ws, r, 22)
    r += 1

    total_c = sum(summary['country_counts'].values())
    for i, (country, count) in enumerate(
            summary['country_counts'].items()):
        bg = GRAY if i%2==0 else WHITE
        pct = count/total_c*100 if total_c else 0
        set_cell(ws, r, 1, country,     bg=bg, border=True)
        set_cell(ws, r, 2, count,       bg=bg, align="center", border=True)
        set_cell(ws, r, 3, round(pct,1),bg=bg, align="center",
                 border=True, num_format='0.0"%"')
        row_height(ws, r, 20)
        r += 1

    for c, w in [(1,20),(2,14),(3,14),(4,14),(5,14),(6,14)]:
        col_width(ws, c, w)


# ═════════════════════════════════════════════════════════════
# TAB 4 — CASH FLOW
# ═════════════════════════════════════════════════════════════

def build_cashflow(wb, summary, df_cashflow):
    ws = wb.create_sheet("Cash Flow")
    ws.sheet_view.showGridLines = False

    row_height(ws, 1, 40)
    merge_cell(ws, 1, 1, 1, 8,
               value=f"{summary['company']}  |  Cash Flow Statement",
               bold=True, size=14, bg=DARK_BLUE, color=WHITE)

    df_cf = df_cashflow.copy()
    df_cf["month"] = pd.to_datetime(df_cf["month"], errors="coerce")
    df_cf = df_cf.sort_values("month").reset_index(drop=True)

    num_cols = ["cash_inflow_operations","cash_inflow_investing",
                "cash_outflow_operations","cash_outflow_investing",
                "net_cash_flow","closing_cash_balance"]
    for c in num_cols:
        if c in df_cf.columns:
            df_cf[c] = pd.to_numeric(df_cf[c], errors="coerce")

    # Headers
    r = 3
    row_height(ws, r, 25)
    set_cell(ws, r, 1, "Line Item", bold=True,
             bg=DARK_BLUE, color=WHITE, size=11)
    for i, row_data in df_cf.iterrows():
        m = row_data["month"].strftime("%b %Y") \
            if pd.notna(row_data["month"]) else f"Month {i+1}"
        set_cell(ws, r, i+2, m, bold=True,
                 bg=DARK_BLUE, color=WHITE,
                 size=9, align="center")

    rows_def = [
        ("Cash Inflow — Operations",  "cash_inflow_operations",  False),
        ("Cash Inflow — Investing",   "cash_inflow_investing",   False),
        ("Cash Outflow — Operations", "cash_outflow_operations", False),
        ("Cash Outflow — Investing",  "cash_outflow_investing",  False),
        ("Net Cash Flow",             "net_cash_flow",           True),
        ("Closing Cash Balance",      "closing_cash_balance",    True),
    ]

    section_map = {
        "Cash Inflow — Operations":  ("INFLOWS",  MID_BLUE),
        "Cash Outflow — Operations": ("OUTFLOWS", MID_BLUE),
        "Net Cash Flow":             ("SUMMARY",  DARK_GRAY),
    }

    r = 4
    last_section = ""
    for label, col_name, is_total in rows_def:
        if label in section_map:
            sec_label, sec_bg = section_map[label]
            if sec_label != last_section:
                merge_cell(ws, r, 1, r,
                           len(df_cf)+1,
                           value=sec_label,
                           bold=True, size=10,
                           bg=sec_bg, color=WHITE,
                           align="left")
                row_height(ws, r, 22)
                r += 1
                last_section = sec_label

        bg = LIGHT_BLUE if is_total else (GRAY if r%2==0 else WHITE)
        set_cell(ws, r, 1, label,
                 bold=is_total, bg=bg, border=True)

        for i, row_data in df_cf.iterrows():
            val = row_data.get(col_name, 0)
            val = 0 if pd.isna(val) else val
            # Red for negative closing balance
            cell_bg = LIGHT_RED if (is_total and val < 0) else bg
            set_cell(ws, r, i+2, round(val,2),
                     bold=is_total, bg=cell_bg,
                     align="center", border=True,
                     num_format='$#,##0')
        row_height(ws, r, 20)
        r += 1

    col_width(ws, 1, 26)
    for c in range(2, len(df_cf)+2):
        col_width(ws, c, 13)


# ═════════════════════════════════════════════════════════════
# TAB 5 — BALANCE SHEET
# ═════════════════════════════════════════════════════════════

def build_balance_sheet(wb, summary, df_bs):
    ws = wb.create_sheet("Balance Sheet")
    ws.sheet_view.showGridLines = False

    row_height(ws, 1, 40)
    merge_cell(ws, 1, 1, 1, 6,
               value=f"{summary['company']}  |  Balance Sheet",
               bold=True, size=14, bg=DARK_BLUE, color=WHITE)

    df_b = df_bs.copy()
    df_b["quarter"] = pd.to_datetime(df_b["quarter"], errors="coerce")
    df_b["amount"]  = pd.to_numeric(df_b["amount"],   errors="coerce")

    quarters = sorted(df_b["quarter"].dropna().unique())
    q_labels = [f"Q{pd.Timestamp(q).quarter} {pd.Timestamp(q).year}" 
            for q in quarters]

    # Headers
    r = 3
    row_height(ws, r, 25)
    set_cell(ws, r, 1, "Category", bold=True,
             bg=DARK_BLUE, color=WHITE, size=11)
    for i, ql in enumerate(q_labels, 2):
        set_cell(ws, r, i, ql, bold=True,
                 bg=DARK_BLUE, color=WHITE,
                 size=10, align="center")

    sections = [
        ("ASSETS",      "Asset",     LIGHT_GREEN, GREEN),
        ("LIABILITIES", "Liability", LIGHT_RED,   RED),
        ("EQUITY",      "Equity",    LIGHT_BLUE,  MID_BLUE),
    ]

    r = 4
    for sec_label, type_val, light_bg, hdr_bg in sections:
        # Section header
        merge_cell(ws, r, 1, r, len(quarters)+1,
                   value=sec_label, bold=True, size=11,
                   bg=hdr_bg, color=WHITE, align="left")
        row_height(ws, r, 25)
        r += 1

        sec_df = df_b[df_b["type"] == type_val]
        cats   = sec_df["category"].unique()

        for i, cat in enumerate(cats):
            bg = light_bg if i%2==0 else WHITE
            set_cell(ws, r, 1, cat, bg=bg, border=True)

            for j, q in enumerate(quarters, 2):
                val = sec_df[
                    (sec_df["category"]==cat) &
                    (sec_df["quarter"]==q)
                ]["amount"].sum()
                set_cell(ws, r, j, round(val,2),
                         bg=bg, align="center",
                         border=True, num_format='$#,##0')
            row_height(ws, r, 20)
            r += 1

        # Total row
        set_cell(ws, r, 1, f"Total {sec_label.title()}",
                 bold=True, bg=light_bg, border=True)
        for j, q in enumerate(quarters, 2):
            total = sec_df[sec_df["quarter"]==q]["amount"].sum()
            set_cell(ws, r, j, round(total,2),
                     bold=True, bg=light_bg,
                     align="center", border=True,
                     num_format='$#,##0')
        row_height(ws, r, 22)
        r += 2

    col_width(ws, 1, 24)
    for c in range(2, len(quarters)+2):
        col_width(ws, c, 15)


# ═════════════════════════════════════════════════════════════
# MAIN
# ═════════════════════════════════════════════════════════════

def build_excel_report(summary, df_customers,
                       df_revenue, df_expenses,
                       df_cashflow, df_balance_sheet):

    print("\n  Building Excel Report...")
    wb = Workbook()

    build_dashboard(wb, summary)
    build_pl(wb, summary, df_revenue, df_expenses)
    build_customers(wb, summary, df_customers)
    build_cashflow(wb, summary, df_cashflow)
    build_balance_sheet(wb, summary, df_balance_sheet)

    path = config["output"]["excel"]
    wb.save(path)
    print(f"  ✅ Excel saved: {path}")


if __name__ == "__main__":
    import sys
    import os
    sys.path.insert(0, os.path.abspath(
        os.path.join(os.path.dirname(__file__), '..')
    ))
    from engine.kpi import run_all as kpi_run

    summary, df_customers = kpi_run()

    df_revenue       = pd.read_csv("output/clean_revenue.csv")
    df_expenses      = pd.read_csv("output/clean_expenses.csv")
    df_cashflow      = pd.read_csv("output/clean_cash_flow.csv")
    df_balance_sheet = pd.read_csv("output/clean_balance_sheet.csv")

    build_excel_report(summary, df_customers,
                       df_revenue, df_expenses,
                       df_cashflow, df_balance_sheet)