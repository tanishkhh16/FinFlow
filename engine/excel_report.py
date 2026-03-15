"""
excel_report.py  —  engine/ folder mein jaayegi
Kaam: output/kpi/ se kpi_monthly.csv + kpi_summary.csv padho
      aur ek professional multi-tab Excel report banao.

Usage:
  python engine/excel_report.py
"""

import os
import json
import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Paths ──────────────────────────────────────────────────────
ROOT_DIR   = Path(__file__).parent.parent
KPI_DIR    = ROOT_DIR / "output" / "kpi"
REPORT_DIR = ROOT_DIR / "output" / "reports"
os.makedirs(REPORT_DIR, exist_ok=True)

# ── Config (company name ke liye) ─────────────────────────────
_cfg_path = ROOT_DIR / "config.json"
if _cfg_path.exists():
    with open(_cfg_path, "r") as f:
        config = json.load(f)
    COMPANY = config.get("company_name", "Company")
else:
    config  = {}
    COMPANY = "Company"

# ── Color palette ──────────────────────────────────────────────
DARK_BLUE   = "1B2A4A"
MID_BLUE    = "2E5090"
LIGHT_BLUE  = "D6E4F7"
ACCENT_TEAL = "00838F"
GREEN_BG    = "1A7A4A"
LIGHT_GREEN = "E8F5E9"
RED_BG      = "C0392B"
LIGHT_RED   = "FADBD8"
ORANGE      = "E67E22"
AMBER       = "FFF3CD"
WHITE       = "FFFFFF"
GRAY        = "F5F7FA"
MID_GRAY    = "CFD8DC"
DARK_GRAY   = "455A64"

# ── Currency symbol ───────────────────────────────────────────
CUR = "₹"                  # Change to "$" if needed
NUM_FMT   = f'_({CUR}#,##0_);({CUR}#,##0);"-"'
PCT_FMT   = '0.0%;-0.0%;"-"'
RATIO_FMT = '0.0x;-0.0x;"-"'
INT_FMT   = '#,##0;-#,##0;"-"'


# ═══════════════════════════════════════════════════════════════
# STYLE HELPERS
# ═══════════════════════════════════════════════════════════════

def _thin():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def _thick_bottom():
    thin  = Side(style="thin",   color="CCCCCC")
    thick = Side(style="medium", color="1B2A4A")
    return Border(left=thin, right=thin, top=thin, bottom=thick)


def sc(ws, row, col, value="",
       bold=False, size=10, color="000000",
       bg=None, align="left", border=False,
       num_format=None, italic=False, wrap=False):
    """Set cell with full styling."""
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(name="Arial", bold=bold, size=size,
                       color=color, italic=italic)
    c.alignment = Alignment(horizontal=align, vertical="center",
                             wrap_text=wrap)
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    if border:
        c.border = _thin()
    if num_format:
        c.number_format = num_format
    return c


def mc(ws, r1, c1, r2, c2, value="",
       bold=True, size=11, color=WHITE, bg=DARK_BLUE,
       align="center", italic=False):
    """Merge cells and style."""
    ws.merge_cells(start_row=r1, start_column=c1,
                   end_row=r2,   end_column=c2)
    c = ws.cell(row=r1, column=c1, value=value)
    c.font      = Font(name="Arial", bold=bold, size=size,
                       color=color, italic=italic)
    c.fill      = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical="center",
                             wrap_text=False)
    return c


def cw(ws, col, width):
    ws.column_dimensions[get_column_letter(col)].width = width

def rh(ws, row, height):
    ws.row_dimensions[row].height = height

def flag_color(val, good_high=True, warn_thresh=None, bad_thresh=None):
    """Returns bg color based on value direction."""
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return MID_GRAY
    if good_high:
        if bad_thresh  is not None and val < bad_thresh:  return LIGHT_RED
        if warn_thresh is not None and val < warn_thresh: return AMBER
        return LIGHT_GREEN
    else:
        if bad_thresh  is not None and val > bad_thresh:  return LIGHT_RED
        if warn_thresh is not None and val > warn_thresh: return AMBER
        return LIGHT_GREEN


def _section_header(ws, row, start_col, end_col, title,
                    bg=MID_BLUE, size=10, height=22):
    mc(ws, row, start_col, row, end_col, value=title,
       bold=True, size=size, bg=bg, color=WHITE, align="left")
    rh(ws, row, height)
    return row + 1


def _col_headers(ws, row, headers, bg=LIGHT_BLUE, height=22):
    for ci, h in enumerate(headers, 1):
        sc(ws, row, ci, h, bold=True, bg=bg, color=DARK_BLUE,
           align="center", border=True, size=9)
    rh(ws, row, height)
    return row + 1


# ═══════════════════════════════════════════════════════════════
# TAB 1 — EXECUTIVE DASHBOARD
# ═══════════════════════════════════════════════════════════════

def build_dashboard(wb: Workbook, kpi_s: pd.Series, df_monthly: pd.DataFrame):
    ws = wb.active
    ws.title = "Dashboard"
    ws.sheet_view.showGridLines = False

    today = datetime.today().strftime("%d %b %Y")

    # ── Title ─────────────────────────────────────────────────
    rh(ws, 1, 48)
    mc(ws, 1, 1, 1, 12,
       value=f"{COMPANY}  |  Executive Dashboard  |  {today}",
       bold=True, size=16, bg=DARK_BLUE, color=WHITE)
    rh(ws, 2, 6)

    # ── KPI Hero Cards ────────────────────────────────────────
    rh(ws, 3, 22)
    mc(ws, 3, 1, 3, 12, value="KEY PERFORMANCE INDICATORS — FY SUMMARY",
       bold=True, size=10, bg=MID_BLUE, color=WHITE, align="left")

    # 6 KPI cards: 2 rows × 3 cols each (col span = 4)
    hero_kpis = [
        ("TOTAL REVENUE",    kpi_s.get("total_revenue", 0),         CUR,     GREEN_BG,  None, None),
        ("TOTAL PAID REV",   kpi_s.get("total_paid_revenue", 0),    CUR,     ACCENT_TEAL, None, None),
        ("FINAL ARR",        kpi_s.get("final_arr", 0),             CUR,     MID_BLUE,  None, None),
        ("FINAL NET MRR",    kpi_s.get("final_net_mrr", 0),         CUR,     MID_BLUE,  None, None),
        ("ACTIVE CUSTOMERS", kpi_s.get("final_end_customers", 0),   "",      DARK_GRAY, None, None),
        ("TOTAL NEW CUSTS",  kpi_s.get("total_new_customers", 0),   "",      DARK_GRAY, None, None),
    ]

    rh(ws, 4, 18); rh(ws, 5, 40); rh(ws, 6, 16); rh(ws, 7, 6)

    for idx, (label, val, prefix, bg, _, __) in enumerate(hero_kpis):
        col_start = (idx % 3) * 4 + 1
        if idx == 3:
            rh(ws, 8, 18); rh(ws, 9, 40); rh(ws, 10, 16); rh(ws, 11, 6)
        row_base = 4 if idx < 3 else 8

        mc(ws, row_base,   col_start, row_base,   col_start+3,
           value=label, bold=True, size=8, bg=bg, color=WHITE)
        if prefix == CUR:
            disp = f"{CUR}{val:,.0f}"
        else:
            disp = f"{int(val):,}" if val == int(val) else f"{val:,.1f}"
        mc(ws, row_base+1, col_start, row_base+1, col_start+3,
           value=disp, bold=True, size=20, bg=bg, color=WHITE)
        mc(ws, row_base+2, col_start, row_base+2, col_start+3,
           value="", bold=False, size=9, bg=bg, color=WHITE)

    rh(ws, 12, 6)

    # ── Health Scorecard ──────────────────────────────────────
    rh(ws, 13, 22)
    mc(ws, 13, 1, 13, 12, value="FINANCIAL HEALTH SCORECARD",
       bold=True, size=10, bg=MID_BLUE, color=WHITE, align="left")

    health_rows = [
        # (Label,                    value,                                      fmt,        good_high, warn,   bad)
        ("Gross Margin",             kpi_s.get("avg_gross_margin_pct",  0),     "pct",      True,  50,  30),
        ("Net Margin",               kpi_s.get("avg_net_margin_pct",    0),     "pct",      True,  10,   0),
        ("Avg Monthly Churn Rate",   kpi_s.get("avg_monthly_churn_rate_pct",0), "pct",      False,  5,  10),
        ("Avg Annual Churn Rate",    kpi_s.get("avg_annual_churn_rate_pct", 0), "pct",      False, 30,  50),
        ("Avg LTV",                  kpi_s.get("avg_ltv",               0),     "currency", True,   0,   0),
        ("Avg CAC",                  kpi_s.get("avg_cac",               0),     "currency", True,   0,   0),
        ("LTV : CAC Ratio",          kpi_s.get("avg_ltv_cac_ratio",     0),     "ratio",    True,   3,   1),
        ("CAC Payback (months)",     kpi_s.get("avg_cac_payback_months",0),     "num",      False, 18,  36),
        ("Avg MoM Revenue Growth",   kpi_s.get("avg_mom_growth_pct",    0),     "pct",      True,   5,   0),
        ("Total COGS",               kpi_s.get("total_cogs",            0),     "currency", False,  0,   0),
        ("Total OPEX",               kpi_s.get("total_opex",            0),     "currency", False,  0,   0),
        ("Total Gross Profit",       kpi_s.get("total_gross_profit",    0),     "currency", True,   0,   0),
        ("Total Operating Profit",   kpi_s.get("total_operating_profit",0),     "currency", True,   0,   0),
        ("Total New Customers",      kpi_s.get("total_new_customers",   0),     "int",      True,   0,   0),
        ("Total Churned Customers",  kpi_s.get("total_churned_customers",0),    "int",      False,  0,   0),
        ("Pending Revenue",          kpi_s.get("total_pending_revenue", 0),     "currency", False,  0,   0),
        ("Partial Revenue",          kpi_s.get("total_partial_revenue", 0),     "currency", False,  0,   0),
    ]

    r = 14
    for i, (label, val, fmt, good_high, warn_t, bad_t) in enumerate(health_rows):
        bg = GRAY if i % 2 == 0 else WHITE

        # Value formatting
        if fmt == "pct":
            disp = f"{val:.1f}%"
        elif fmt == "currency":
            disp = f"{CUR}{val:,.0f}"
        elif fmt == "ratio":
            disp = f"{val:.2f}x"
        elif fmt == "int":
            disp = f"{int(val):,}"
        else:
            disp = f"{val:.1f}"

        # Health color (right cell)
        h_bg = flag_color(val, good_high,
                          warn_thresh=warn_t if warn_t else None,
                          bad_thresh=bad_t  if bad_t  else None)

        mc(ws, r, 1, r, 8,  value=label, bold=False, size=10,
           bg=bg, color="1B2A4A", align="left")
        mc(ws, r, 9, r, 12, value=disp,  bold=True,  size=10,
           bg=h_bg, color="000000", align="center")
        rh(ws, r, 22)
        r += 1

    # ── Monthly trend mini-table ───────────────────────────────
    rh(ws, r, 6); r += 1
    rh(ws, r, 22)
    mc(ws, r, 1, r, 12, value="MONTHLY TREND SUMMARY (last 6 months)",
       bold=True, size=10, bg=MID_BLUE, color=WHITE, align="left")
    r += 1

    trend_cols = ["month", "total_revenue", "net_mrr", "gross_margin_pct",
                  "net_margin_pct", "churn_rate_pct", "ltv_cac_ratio",
                  "new_customers", "end_customers"]
    trend_hdrs = ["Month", f"Revenue ({CUR})", f"Net MRR ({CUR})",
                  "Gross%", "Net%", "Churn%", "LTV:CAC",
                  "New Custs", "End Custs"]

    col_map = {h: i+1 for i, h in enumerate(trend_hdrs)}
    for ci, h in enumerate(trend_hdrs, 1):
        sc(ws, r, ci, h, bold=True, bg=LIGHT_BLUE, color=DARK_BLUE,
           align="center", border=True, size=9)
    rh(ws, r, 22); r += 1

    last6 = df_monthly.tail(6).reset_index(drop=True)
    for i, row_data in last6.iterrows():
        bg = GRAY if i % 2 == 0 else WHITE
        sc(ws, r, 1, str(row_data.get("month", "")), bg=bg, border=True, bold=True)
        sc(ws, r, 2, row_data.get("total_revenue", 0),    bg=bg, align="center", border=True, num_format=NUM_FMT)
        sc(ws, r, 3, row_data.get("net_mrr", 0),          bg=bg, align="center", border=True, num_format=NUM_FMT)
        sc(ws, r, 4, row_data.get("gross_margin_pct", 0) / 100, bg=bg, align="center", border=True, num_format=PCT_FMT)
        sc(ws, r, 5, row_data.get("net_margin_pct",   0) / 100, bg=bg, align="center", border=True, num_format=PCT_FMT)
        sc(ws, r, 6, row_data.get("churn_rate_pct",   0) / 100, bg=bg, align="center", border=True, num_format=PCT_FMT)
        sc(ws, r, 7, row_data.get("ltv_cac_ratio",    0),        bg=bg, align="center", border=True, num_format=RATIO_FMT)
        sc(ws, r, 8, int(row_data.get("new_customers", 0)),      bg=bg, align="center", border=True)
        sc(ws, r, 9, int(row_data.get("end_customers", 0)),      bg=bg, align="center", border=True)
        rh(ws, r, 20); r += 1

    # Column widths
    for col, w in [(1,22),(2,16),(3,16),(4,12),(5,12),(6,12),(7,10),(8,12),(9,12),(10,12),(11,12),(12,12)]:
        cw(ws, col, w)


# ═══════════════════════════════════════════════════════════════
# TAB 2 — MONTHLY KPI TABLE (all columns from kpi_monthly.csv)
# ═══════════════════════════════════════════════════════════════

def build_monthly_kpi(wb: Workbook, df: pd.DataFrame):
    ws = wb.create_sheet("Monthly KPIs")
    ws.sheet_view.showGridLines = False

    rh(ws, 1, 44)
    mc(ws, 1, 1, 1, 30,
       value=f"{COMPANY}  |  Monthly KPI Detail",
       bold=True, size=14, bg=DARK_BLUE, color=WHITE)
    rh(ws, 2, 6)

    # Column definitions: (header, df_col, num_format, width)
    COL_DEF = [
        ("Month",              "month",               "@",        13),
        # Revenue
        (f"Total Rev ({CUR})",    "total_revenue",       NUM_FMT,    14),
        (f"Paid Rev ({CUR})",     "paid_revenue",        NUM_FMT,    14),
        (f"Partial Rev ({CUR})",  "partial_revenue",     NUM_FMT,    14),
        (f"Pending Rev ({CUR})",  "not_paid_revenue",    NUM_FMT,    14),
        # MRR / ARR
        (f"Net MRR ({CUR})",      "net_mrr",             NUM_FMT,    14),
        (f"ARR ({CUR})",          "arr",                 NUM_FMT,    14),
        (f"New MRR ({CUR})",      "new_mrr",             NUM_FMT,    14),
        (f"Churned MRR ({CUR})",  "churned_mrr",         NUM_FMT,    14),
        # Customers
        ("New Custs",          "new_customers",       INT_FMT,    11),
        ("Beg Custs",          "beg_customers",       INT_FMT,    11),
        ("Churned Custs",      "churned_customers",   INT_FMT,    11),
        ("End Custs",          "end_customers",       INT_FMT,    11),
        ("Churn Rate %",       "churn_rate_pct",      "0.0%;-0.0%", 12),
        # Cost / Profit
        (f"COGS ({CUR})",         "total_cogs",          NUM_FMT,    14),
        (f"Gross Profit ({CUR})", "gross_profit",        NUM_FMT,    14),
        ("Gross Margin %",     "gross_margin_pct",    "0.0%;-0.0%", 13),
        (f"OPEX ({CUR})",         "total_opex",          NUM_FMT,    14),
        (f"Op Profit ({CUR})",    "operating_profit",    NUM_FMT,    14),
        ("Net Margin %",       "net_margin_pct",      "0.0%;-0.0%", 12),
        ("MoM Growth %",       "mom_growth_pct",      "0.0%;-0.0%", 13),
        # Unit Economics
        (f"LTV ({CUR})",          "ltv",                 NUM_FMT,    13),
        (f"CAC ({CUR})",          "cac",                 NUM_FMT,    13),
        ("LTV:CAC",            "ltv_cac_ratio",       RATIO_FMT,  10),
        ("CAC Payback (mo)",   "cac_payback_months",  "0.0",      13),
        # Cash
        (f"Cash Balance ({CUR})", "cash_balance",        NUM_FMT,    15),
        (f"Burn Rate ({CUR})",    "burn_rate",           NUM_FMT,    14),
        ("Runway (mo)",        "runway_months",       "0.0",      12),
    ]

    headers    = [c[0] for c in COL_DEF]
    df_cols    = [c[1] for c in COL_DEF]
    fmts       = [c[2] for c in COL_DEF]
    col_widths = [c[3] for c in COL_DEF]

    # Section color bands for header row
    SECTION_COLORS = {
        "Month":              DARK_BLUE,
        f"Total Rev ({CUR})":    MID_BLUE,
        f"Net MRR ({CUR})":      ACCENT_TEAL,
        "New Custs":          "2E7D32",
        f"COGS ({CUR})":         "6A1B9A",
        f"LTV ({CUR})":          "E65100",
        f"Cash Balance ({CUR})": "00695C",
    }

    section_starts = {
        1: (DARK_BLUE,   "PERIOD"),
        2: (MID_BLUE,    "REVENUE"),
        6: (ACCENT_TEAL, "MRR / ARR"),
        10:(GREEN_BG,    "CUSTOMERS"),
        15:("6A1B9A",    "COSTS & PROFITABILITY"),
        22:("E65100",    "UNIT ECONOMICS"),
        27:("00695C",    "CASH FLOW"),
    }

    # Section sub-header row
    r = 3
    rh(ws, r, 20)
    for ci in range(1, len(COL_DEF)+1):
        bg = DARK_BLUE
        for start_col, (color, _) in sorted(section_starts.items()):
            if ci >= start_col:
                bg = color
        sc(ws, r, ci, "", bg=bg)

    # Section labels (merged)
    for ci, (color, label) in sorted(section_starts.items()):
        # find end
        sorted_keys = sorted(section_starts.keys())
        idx_in_sorted = sorted_keys.index(ci)
        end_ci = sorted_keys[idx_in_sorted+1]-1 if idx_in_sorted+1 < len(sorted_keys) else len(COL_DEF)
        mc(ws, 3, ci, 3, end_ci, value=label,
           bold=True, size=8, bg=color, color=WHITE, align="center")

    r = 4
    rh(ws, r, 26)
    for ci, (h, _, __, ___) in enumerate(COL_DEF, 1):
        bg = DARK_BLUE
        for start_col, (color, _label) in sorted(section_starts.items()):
            if ci >= start_col:
                bg = color
        sc(ws, r, ci, h, bold=True, bg=bg, color=WHITE,
           align="center", border=True, size=9, wrap=True)
    r += 1

    # Data rows
    for ri, row_data in df.iterrows():
        row_bg = GRAY if ri % 2 == 0 else WHITE
        for ci, (_, col_name, fmt, __) in enumerate(COL_DEF, 1):
            val = row_data.get(col_name, 0)
            if col_name == "month":
                sc(ws, r, ci, str(val), bg=row_bg, bold=True, border=True)
            elif col_name in ("new_customers", "beg_customers",
                              "churned_customers", "end_customers"):
                try:
                    val = int(float(val))
                except:
                    val = 0
                sc(ws, r, ci, val, bg=row_bg, align="center",
                   border=True, num_format=INT_FMT)
            elif fmt in (PCT_FMT, "0.0%;-0.0%"):
                try:
                    val = float(val) / 100.0
                except:
                    val = 0.0
                # Color code margins
                if col_name == "gross_margin_pct":
                    cell_bg = flag_color(val*100, True, 50, 30)
                elif col_name == "net_margin_pct":
                    cell_bg = flag_color(val*100, True, 10, 0)
                elif col_name == "churn_rate_pct":
                    cell_bg = flag_color(val*100, False, 5, 10)
                elif col_name == "mom_growth_pct":
                    cell_bg = flag_color(val*100, True, 5, 0)
                else:
                    cell_bg = row_bg
                sc(ws, r, ci, val, bg=cell_bg, align="center",
                   border=True, num_format=fmt)
            else:
                try:
                    val = float(val) if val not in ("", None) else 0.0
                except:
                    val = 0.0
                # Color code ratio
                if col_name == "ltv_cac_ratio":
                    cell_bg = flag_color(val, True, 3, 1)
                    sc(ws, r, ci, val, bg=cell_bg, align="center",
                       border=True, num_format=RATIO_FMT)
                else:
                    sc(ws, r, ci, val, bg=row_bg, align="center",
                       border=True, num_format=fmt)
        rh(ws, r, 20)
        r += 1

    # Totals / averages footer
    rh(ws, r, 6); r += 1
    rh(ws, r, 24)
    sum_cols  = {"total_revenue","paid_revenue","partial_revenue","not_paid_revenue",
                 "net_mrr","arr","new_mrr","churned_mrr","new_customers",
                 "churned_customers","total_cogs","gross_profit","total_opex",
                 "operating_profit"}
    avg_cols  = {"gross_margin_pct","net_margin_pct","churn_rate_pct",
                 "mom_growth_pct","ltv_cac_ratio","cac_payback_months","runway_months"}

    sc(ws, r, 1, "FY TOTAL / AVG", bold=True, bg=DARK_BLUE,
       color=WHITE, size=10)
    for ci, (_, col_name, fmt, __) in enumerate(COL_DEF[1:], 2):
        try:
            if col_name in sum_cols:
                val = df[col_name].sum()
                if col_name in ("new_customers","churned_customers"):
                    val = int(val)
            elif col_name in avg_cols:
                val = df[col_name].mean()
                if fmt in (PCT_FMT, "0.0%;-0.0%"):
                    val = val / 100.0
            else:
                val = df[col_name].iloc[-1]   # last value for stock metrics
        except:
            val = 0
        sc(ws, r, ci, val, bold=True, bg=LIGHT_BLUE,
           align="center", border=True,
           num_format=fmt if fmt != PCT_FMT else "0.0%;-0.0%")
    rh(ws, r, 26)

    # Column widths
    for ci, (_, __, ___, w) in enumerate(COL_DEF, 1):
        cw(ws, ci, w)


# ═══════════════════════════════════════════════════════════════
# TAB 3 — FY SUMMARY KPIs
# ═══════════════════════════════════════════════════════════════

def build_fy_summary(wb: Workbook, kpi_s: pd.Series):
    ws = wb.create_sheet("FY Summary")
    ws.sheet_view.showGridLines = False

    rh(ws, 1, 44)
    mc(ws, 1, 1, 1, 8,
       value=f"{COMPANY}  |  FY KPI Summary",
       bold=True, size=14, bg=DARK_BLUE, color=WHITE)
    rh(ws, 2, 6)

    sections = [
        ("REVENUE", [
            ("Total Revenue",               "total_revenue",           NUM_FMT,  True,  0,    0),
            ("Total Paid Revenue",          "total_paid_revenue",      NUM_FMT,  True,  0,    0),
            ("Total Partial Revenue",       "total_partial_revenue",   NUM_FMT,  False, 0,    0),
            ("Total Pending Revenue",       "total_pending_revenue",   NUM_FMT,  False, 0,    0),
        ]),
        ("MRR / ARR", [
            ("Final Net MRR",               "final_net_mrr",           NUM_FMT,  True,  0,    0),
            ("Final ARR",                   "final_arr",               NUM_FMT,  True,  0,    0),
        ]),
        ("PROFITABILITY", [
            ("Total COGS",                  "total_cogs",              NUM_FMT,  False, 0,    0),
            ("Total OPEX",                  "total_opex",              NUM_FMT,  False, 0,    0),
            ("Total Gross Profit",          "total_gross_profit",      NUM_FMT,  True,  0,    0),
            ("Total Operating Profit",      "total_operating_profit",  NUM_FMT,  True,  0,    0),
            ("Avg Gross Margin %",          "avg_gross_margin_pct",    "0.00%",  True,  50,   30),
            ("Avg Net Margin %",            "avg_net_margin_pct",      "0.00%",  True,  10,   0),
        ]),
        ("CUSTOMERS", [
            ("Final Active Customers",      "final_end_customers",     INT_FMT,  True,  0,    0),
            ("Total New Customers",         "total_new_customers",     INT_FMT,  True,  0,    0),
            ("Total Churned Customers",     "total_churned_customers", INT_FMT,  False, 0,    0),
            ("Avg Monthly Churn Rate %",    "avg_monthly_churn_rate_pct", "0.00%", False, 5, 10),
            ("Avg Annual Churn Rate %",     "avg_annual_churn_rate_pct",  "0.00%", False, 30, 50),
        ]),
        ("UNIT ECONOMICS", [
            ("Avg LTV",                     "avg_ltv",                 NUM_FMT,  True,  0,    0),
            ("Avg CAC",                     "avg_cac",                 NUM_FMT,  False, 0,    0),
            ("Avg LTV : CAC Ratio",         "avg_ltv_cac_ratio",       "0.00x",  True,  3,    1),
            ("CAC Payback (months)",        "avg_cac_payback_months",  "0.0",    False, 18,   36),
        ]),
        ("GROWTH", [
            ("Avg MoM Revenue Growth %",    "avg_mom_growth_pct",      "0.00%",  True,  5,    0),
        ]),
    ]

    section_colors = {
        "REVENUE":        MID_BLUE,
        "MRR / ARR":      ACCENT_TEAL,
        "PROFITABILITY":  "6A1B9A",
        "CUSTOMERS":      GREEN_BG,
        "UNIT ECONOMICS": "E65100",
        "GROWTH":         DARK_GRAY,
    }

    r = 3
    # Header row
    rh(ws, r, 26)
    for ci, h in enumerate(["KPI", "Value", "Health"], 1):
        sc(ws, r, ci, h, bold=True, bg=DARK_BLUE, color=WHITE,
           align="center", border=True, size=11)
    r += 1

    for sec_name, items in sections:
        r = _section_header(ws, r, 1, 3, sec_name,
                            bg=section_colors.get(sec_name, MID_BLUE),
                            size=10, height=24)
        for i, (label, key, fmt, good_high, warn_t, bad_t) in enumerate(items):
            raw_val  = kpi_s.get(key, 0)
            try:    raw_val = float(raw_val)
            except: raw_val = 0.0

            bg = GRAY if i % 2 == 0 else WHITE

            # Format display value
            if "%" in fmt or fmt == "0.00%":
                disp = raw_val / 100.0   # store as fraction for Excel pct fmt
                h_bg = flag_color(raw_val, good_high,
                                  warn_thresh=warn_t if warn_t else None,
                                  bad_thresh=bad_t   if bad_t  else None)
            elif "x" in fmt:
                disp = raw_val
                h_bg = flag_color(raw_val, good_high,
                                  warn_thresh=warn_t if warn_t else None,
                                  bad_thresh=bad_t   if bad_t  else None)
            else:
                disp = raw_val
                h_bg = bg  # neutral for plain numbers

            sc(ws, r, 1, label, bg=bg, bold=False, border=True, size=10)
            sc(ws, r, 2, disp,  bg=bg, align="center", border=True,
               num_format=fmt, bold=True, size=10)
            sc(ws, r, 3, "",    bg=h_bg, align="center", border=True)
            rh(ws, r, 22)
            r += 1

    # Note row
    rh(ws, r, 6); r += 1
    sc(ws, r, 1,
       "Note: Color coding — Green = Good | Amber = Watch | Red = Action Needed",
       italic=True, size=9, color="555555")
    rh(ws, r, 18)

    cw(ws, 1, 35); cw(ws, 2, 20); cw(ws, 3, 18)


# ═══════════════════════════════════════════════════════════════
# TAB 4 — REVENUE ANALYSIS
# ═══════════════════════════════════════════════════════════════

def build_revenue_analysis(wb: Workbook, df: pd.DataFrame):
    ws = wb.create_sheet("Revenue Analysis")
    ws.sheet_view.showGridLines = False

    rh(ws, 1, 44)
    mc(ws, 1, 1, 1, 10,
       value=f"{COMPANY}  |  Revenue Analysis",
       bold=True, size=14, bg=DARK_BLUE, color=WHITE)
    rh(ws, 2, 6)

    rev_cols = [
        ("Month",                   "month",            "@"),
        (f"Total Revenue ({CUR})",     "total_revenue",    NUM_FMT),
        (f"Paid ({CUR})",              "paid_revenue",     NUM_FMT),
        (f"Partial ({CUR})",           "partial_revenue",  NUM_FMT),
        (f"Pending ({CUR})",           "not_paid_revenue", NUM_FMT),
        (f"Net MRR ({CUR})",           "net_mrr",          NUM_FMT),
        (f"ARR ({CUR})",               "arr",              NUM_FMT),
        (f"New MRR ({CUR})",           "new_mrr",          NUM_FMT),
        (f"Churned MRR ({CUR})",       "churned_mrr",      NUM_FMT),
        ("MoM Growth %",            "mom_growth_pct",   "0.0%;-0.0%"),
    ]

    r = 3
    rh(ws, r, 22)
    _section_header(ws, r, 1, len(rev_cols),
                    "MONTHLY REVENUE BREAKDOWN", bg=MID_BLUE, size=10)
    r += 1

    for ci, (h, _, __) in enumerate(rev_cols, 1):
        sc(ws, r, ci, h, bold=True, bg=LIGHT_BLUE, color=DARK_BLUE,
           align="center", border=True, size=9, wrap=True)
    rh(ws, r, 28); r += 1

    # Data
    for ri, row_data in df.iterrows():
        bg = GRAY if ri % 2 == 0 else WHITE
        for ci, (_, col_name, fmt) in enumerate(rev_cols, 1):
            val = row_data.get(col_name, 0)
            if col_name == "month":
                sc(ws, r, ci, str(val), bg=bg, bold=True, border=True)
            elif fmt == "0.0%;-0.0%":
                try: val = float(val) / 100.0
                except: val = 0.0
                cell_bg = flag_color(val*100, True, 5, 0)
                sc(ws, r, ci, val, bg=cell_bg, align="center", border=True, num_format=fmt)
            else:
                try: val = float(val) if val not in ("", None) else 0.0
                except: val = 0.0
                sc(ws, r, ci, val, bg=bg, align="center", border=True, num_format=fmt)
        rh(ws, r, 20); r += 1

    # FY totals
    rh(ws, r, 6); r += 1
    sc(ws, r, 1, "FY TOTAL", bold=True, bg=DARK_BLUE, color=WHITE, size=10)
    sum_set = {"total_revenue","paid_revenue","partial_revenue",
               "not_paid_revenue","net_mrr","arr","new_mrr","churned_mrr"}
    for ci, (_, col_name, fmt) in enumerate(rev_cols[1:], 2):
        try:
            if col_name in sum_set:
                val = df[col_name].sum()
            elif col_name == "mom_growth_pct":
                val = df[col_name].mean() / 100.0
            else:
                val = df[col_name].iloc[-1]
        except: val = 0
        sc(ws, r, ci, val, bold=True, bg=LIGHT_BLUE,
           align="center", border=True, num_format=fmt)
    rh(ws, r, 26)

    # Column widths
    widths = [13,16,14,14,14,14,14,14,14,13]
    for ci, w in enumerate(widths, 1):
        cw(ws, ci, w)


# ═══════════════════════════════════════════════════════════════
# TAB 5 — UNIT ECONOMICS
# ═══════════════════════════════════════════════════════════════

def build_unit_economics(wb: Workbook, df: pd.DataFrame, kpi_s: pd.Series):
    ws = wb.create_sheet("Unit Economics")
    ws.sheet_view.showGridLines = False

    rh(ws, 1, 44)
    mc(ws, 1, 1, 1, 10,
       value=f"{COMPANY}  |  Unit Economics",
       bold=True, size=14, bg=DARK_BLUE, color=WHITE)
    rh(ws, 2, 6)

    # Monthly LTV / CAC / Payback table
    r = 3
    rh(ws, r, 22)
    mc(ws, r, 1, r, 7,
       value="MONTHLY UNIT ECONOMICS",
       bold=True, size=10, bg=MID_BLUE, color=WHITE, align="left")
    r += 1

    ue_cols = [
        ("Month",               "month",              "@"),
        ("End Customers",       "end_customers",      INT_FMT),
        (f"Net MRR ({CUR})",       "net_mrr",            NUM_FMT),
        (f"LTV ({CUR})",           "ltv",                NUM_FMT),
        (f"CAC ({CUR})",           "cac",                NUM_FMT),
        ("LTV : CAC",           "ltv_cac_ratio",      RATIO_FMT),
        ("CAC Payback (mo)",    "cac_payback_months", "0.0"),
    ]
    for ci, (h, _, __) in enumerate(ue_cols, 1):
        sc(ws, r, ci, h, bold=True, bg=LIGHT_BLUE, color=DARK_BLUE,
           align="center", border=True, size=9)
    rh(ws, r, 22); r += 1

    for ri, row_data in df.iterrows():
        bg = GRAY if ri % 2 == 0 else WHITE
        for ci, (_, col_name, fmt) in enumerate(ue_cols, 1):
            val = row_data.get(col_name, 0)
            if col_name == "month":
                sc(ws, r, ci, str(val), bg=bg, bold=True, border=True)
            elif col_name in ("end_customers",):
                try: val = int(float(val))
                except: val = 0
                sc(ws, r, ci, val, bg=bg, align="center", border=True, num_format=INT_FMT)
            elif col_name == "ltv_cac_ratio":
                try: val = float(val)
                except: val = 0.0
                cell_bg = flag_color(val, True, 3, 1)
                sc(ws, r, ci, val, bg=cell_bg, align="center", border=True, num_format=RATIO_FMT)
            else:
                try: val = float(val) if val not in ("",None) else 0.0
                except: val = 0.0
                sc(ws, r, ci, val, bg=bg, align="center", border=True, num_format=fmt)
        rh(ws, r, 20); r += 1

    # FY summary box
    rh(ws, r, 10); r += 1
    rh(ws, r, 22)
    mc(ws, r, 1, r, 7, value="FY UNIT ECONOMICS SUMMARY",
       bold=True, size=10, bg="E65100", color=WHITE, align="left")
    r += 1

    fy_ue = [
        ("Avg LTV",             kpi_s.get("avg_ltv", 0),              NUM_FMT,  True,  0,  0),
        ("Avg CAC",             kpi_s.get("avg_cac", 0),              NUM_FMT,  False, 0,  0),
        ("LTV : CAC Ratio",     kpi_s.get("avg_ltv_cac_ratio", 0),    "0.00x",  True,  3,  1),
        ("CAC Payback (months)",kpi_s.get("avg_cac_payback_months",0),"0.0",    False, 18, 36),
    ]
    for i, (label, val, fmt, good_high, warn_t, bad_t) in enumerate(fy_ue):
        bg = GRAY if i % 2 == 0 else WHITE
        try: val = float(val)
        except: val = 0.0
        h_bg = flag_color(val, good_high,
                          warn_thresh=warn_t if warn_t else None,
                          bad_thresh=bad_t   if bad_t  else None)
        if "x" in fmt:
            disp = val
        elif "%" in fmt:
            disp = val / 100.0
        else:
            disp = val
        sc(ws, r, 1, label, bg=bg, border=True, size=10)
        sc(ws, r, 2, disp,  bg=h_bg, align="center", border=True,
           num_format=fmt, bold=True, size=11)
        rh(ws, r, 22); r += 1

    for ci, w in enumerate([14,14,16,14,14,12,14], 1):
        cw(ws, ci, w)


# ═══════════════════════════════════════════════════════════════
# TAB 6 — CUSTOMER METRICS
# ═══════════════════════════════════════════════════════════════

def build_customer_metrics(wb: Workbook, df: pd.DataFrame, kpi_s: pd.Series):
    ws = wb.create_sheet("Customer Metrics")
    ws.sheet_view.showGridLines = False

    rh(ws, 1, 44)
    mc(ws, 1, 1, 1, 8,
       value=f"{COMPANY}  |  Customer Metrics",
       bold=True, size=14, bg=DARK_BLUE, color=WHITE)
    rh(ws, 2, 6)

    cust_cols = [
        ("Month",               "month",              "@"),
        ("Beg Customers",       "beg_customers",      INT_FMT),
        ("New Customers",       "new_customers",       INT_FMT),
        ("Churned Customers",   "churned_customers",  INT_FMT),
        ("End Customers",       "end_customers",      INT_FMT),
        ("Churn Rate %",        "churn_rate_pct",     "0.0%;-0.0%"),
    ]

    r = 3
    rh(ws, r, 22)
    mc(ws, r, 1, r, len(cust_cols),
       value="MONTHLY CUSTOMER MOVEMENT",
       bold=True, size=10, bg=GREEN_BG, color=WHITE, align="left")
    r += 1

    for ci, (h, _, __) in enumerate(cust_cols, 1):
        sc(ws, r, ci, h, bold=True, bg=LIGHT_GREEN, color="1B2A4A",
           align="center", border=True, size=9)
    rh(ws, r, 22); r += 1

    for ri, row_data in df.iterrows():
        bg = GRAY if ri % 2 == 0 else WHITE
        for ci, (_, col_name, fmt) in enumerate(cust_cols, 1):
            val = row_data.get(col_name, 0)
            if col_name == "month":
                sc(ws, r, ci, str(val), bg=bg, bold=True, border=True)
            elif fmt == "0.0%;-0.0%":
                try: val = float(val) / 100.0
                except: val = 0.0
                cell_bg = flag_color(val*100, False, 5, 10)
                sc(ws, r, ci, val, bg=cell_bg, align="center", border=True, num_format=fmt)
            else:
                try: val = int(float(val))
                except: val = 0
                # Color new vs churned
                if col_name == "new_customers":
                    cell_bg = LIGHT_GREEN
                elif col_name == "churned_customers":
                    cell_bg = LIGHT_RED if val > 0 else bg
                else:
                    cell_bg = bg
                sc(ws, r, ci, val, bg=cell_bg, align="center", border=True, num_format=fmt)
        rh(ws, r, 20); r += 1

    # FY customer summary
    rh(ws, r, 10); r += 1
    rh(ws, r, 22)
    mc(ws, r, 1, r, len(cust_cols), value="FY CUSTOMER SUMMARY",
       bold=True, size=10, bg=GREEN_BG, color=WHITE, align="left")
    r += 1

    fy_custs = [
        ("Total New Customers",        kpi_s.get("total_new_customers",   0),   INT_FMT),
        ("Total Churned Customers",    kpi_s.get("total_churned_customers",0),   INT_FMT),
        ("Final Active Customers",     kpi_s.get("final_end_customers",   0),   INT_FMT),
        ("Avg Monthly Churn Rate %",   kpi_s.get("avg_monthly_churn_rate_pct",0),"0.00%"),
        ("Avg Annual Churn Rate %",    kpi_s.get("avg_annual_churn_rate_pct", 0),"0.00%"),
    ]
    for i, (label, val, fmt) in enumerate(fy_custs):
        bg = GRAY if i % 2 == 0 else WHITE
        try: val = float(val)
        except: val = 0.0
        if "%" in fmt:
            disp = val / 100.0
        elif fmt == INT_FMT:
            disp = int(val)
        else:
            disp = val
        sc(ws, r, 1, label, bg=bg, border=True, size=10)
        sc(ws, r, 2, disp,  bg=bg, align="center", border=True,
           num_format=fmt, bold=True, size=10)
        rh(ws, r, 22); r += 1

    for ci, w in enumerate([14,15,15,15,14,14], 1):
        cw(ws, ci, w)


# ═══════════════════════════════════════════════════════════════
# TAB 7 — P&L STATEMENT
# ═══════════════════════════════════════════════════════════════

def build_pl(wb: Workbook, df: pd.DataFrame):
    ws = wb.create_sheet("P&L Statement")
    ws.sheet_view.showGridLines = False

    rh(ws, 1, 44)
    mc(ws, 1, 1, 1, 14,
       value=f"{COMPANY}  |  Profit & Loss Statement",
       bold=True, size=14, bg=DARK_BLUE, color=WHITE)
    rh(ws, 2, 6)

    months = df["month"].astype(str).tolist()

    # Header
    r = 3; rh(ws, r, 26)
    sc(ws, r, 1, "LINE ITEM", bold=True, bg=DARK_BLUE, color=WHITE, size=11)
    for i, m in enumerate(months, 2):
        sc(ws, r, i, m, bold=True, bg=DARK_BLUE, color=WHITE,
           align="center", border=True, size=9)
    sc(ws, r, len(months)+2, "FY TOTAL", bold=True, bg=DARK_BLUE,
       color=WHITE, align="center", size=10)
    r += 1

    pl_sections = [
        ("REVENUE", [
            ("Total Revenue",       "total_revenue",    False),
            ("  Paid Revenue",      "paid_revenue",     False),
            ("  Partial Revenue",   "partial_revenue",  False),
            ("  Pending Revenue",   "not_paid_revenue", False),
        ], MID_BLUE),
        ("COST OF GOODS SOLD (COGS)", [
            ("Total COGS",          "total_cogs",       True),
        ], "6A1B9A"),
        ("GROSS PROFIT", [
            ("Gross Profit",        "gross_profit",     True),
            ("Gross Margin %",      "gross_margin_pct", False),
        ], ACCENT_TEAL),
        ("OPERATING EXPENSES (OPEX)", [
            ("Total OPEX",          "total_opex",       True),
        ], "E65100"),
        ("OPERATING PROFIT", [
            ("Operating Profit",    "operating_profit", True),
            ("Net Margin %",        "net_margin_pct",   False),
        ], GREEN_BG),
    ]

    for sec_label, items, sec_color in pl_sections:
        rh(ws, r, 22)
        mc(ws, r, 1, r, len(months)+2, value=sec_label,
           bold=True, size=9, bg=sec_color, color=WHITE, align="left")
        r += 1

        for label, col_name, is_subtotal in items:
            is_pct = "pct" in col_name
            bg = LIGHT_BLUE if is_subtotal and not is_pct else (GRAY if r % 2 == 0 else WHITE)

            sc(ws, r, 1, label, bg=bg, bold=is_subtotal,
               border=True, size=10)

            fy_total = 0.0
            for i, (_, row_data) in enumerate(df.iterrows(), 2):
                val = row_data.get(col_name, 0)
                try:    val = float(val)
                except: val = 0.0

                if is_pct:
                    cell_val = val / 100.0
                    fmt = "0.0%;-0.0%"
                    if col_name == "gross_margin_pct":
                        cell_bg = flag_color(val, True, 50, 30)
                    else:
                        cell_bg = flag_color(val, True, 10, 0)
                    sc(ws, r, i, cell_val, bg=cell_bg, align="center",
                       border=True, num_format=fmt, bold=is_subtotal)
                else:
                    # Negative for costs
                    if col_name in ("total_cogs","total_opex"):
                        disp = -abs(val)
                    else:
                        disp = val
                    cell_bg = (LIGHT_RED if col_name in ("total_cogs","total_opex") and val > 0
                               else (LIGHT_GREEN if col_name in ("gross_profit","operating_profit") and val > 0
                                     else bg))
                    sc(ws, r, i, disp, bg=cell_bg, align="center",
                       border=True, num_format=NUM_FMT, bold=is_subtotal)
                    fy_total += disp

            # FY total column
            if not is_pct:
                fy_bg = (LIGHT_GREEN if fy_total > 0 and col_name in ("gross_profit","operating_profit","total_revenue","paid_revenue")
                         else LIGHT_RED if fy_total < 0 else LIGHT_BLUE)
                sc(ws, r, len(months)+2, fy_total, bold=True,
                   bg=fy_bg, align="center", border=True, num_format=NUM_FMT)
            rh(ws, r, 20); r += 1

    cw(ws, 1, 28)
    for c in range(2, len(months)+3):
        cw(ws, c, 14)


# ═══════════════════════════════════════════════════════════════
# TAB 8 — CASH FLOW
# ═══════════════════════════════════════════════════════════════

def build_cashflow(wb: Workbook, df: pd.DataFrame):
    ws = wb.create_sheet("Cash Flow")
    ws.sheet_view.showGridLines = False

    rh(ws, 1, 44)
    mc(ws, 1, 1, 1, 14,
       value=f"{COMPANY}  |  Cash Flow Statement",
       bold=True, size=14, bg=DARK_BLUE, color=WHITE)
    rh(ws, 2, 6)

    months = df["month"].astype(str).tolist()

    r = 3; rh(ws, r, 26)
    sc(ws, r, 1, "LINE ITEM", bold=True, bg=DARK_BLUE, color=WHITE, size=11)
    for i, m in enumerate(months, 2):
        sc(ws, r, i, m, bold=True, bg=DARK_BLUE, color=WHITE,
           align="center", border=True, size=9)
    sc(ws, r, len(months)+2, "FY TOTAL", bold=True, bg=DARK_BLUE,
       color=WHITE, align="center", size=10)
    r += 1

    cf_rows = [
        ("Net Cash Flow",       "net_mrr",             False, MID_BLUE),
        ("Closing Cash Balance","cash_balance",         True,  ACCENT_TEAL),
        ("Monthly Burn Rate",   "burn_rate",            False, RED_BG),
        ("Runway (months)",     "runway_months",        True,  GREEN_BG),
    ]

    for label, col_name, is_total, sec_color in cf_rows:
        rh(ws, r, 22)
        mc(ws, r, 1, r, len(months)+2, value=label.upper(),
           bold=True, size=9, bg=sec_color, color=WHITE, align="left")
        r += 1

        bg = LIGHT_BLUE if is_total else (GRAY if r % 2 == 0 else WHITE)
        sc(ws, r, 1, label, bg=bg, bold=is_total, border=True, size=10)
        fy_total = 0.0
        for i, (_, row_data) in enumerate(df.iterrows(), 2):
            val = row_data.get(col_name, 0)
            try:    val = float(val)
            except: val = 0.0
            cell_bg = (LIGHT_RED   if val < 0 and is_total else
                       LIGHT_GREEN if val > 0 and is_total else bg)
            if col_name == "runway_months":
                sc(ws, r, i, val, bg=cell_bg, align="center",
                   border=True, num_format="0.0")
            else:
                sc(ws, r, i, val, bg=cell_bg, align="center",
                   border=True, num_format=NUM_FMT, bold=is_total)
            fy_total += val

        # FY column
        if col_name != "runway_months":
            fy_bg = LIGHT_RED if fy_total < 0 else LIGHT_GREEN
            sc(ws, r, len(months)+2, fy_total, bold=True,
               bg=fy_bg, align="center", border=True, num_format=NUM_FMT)
        rh(ws, r, 20); r += 1

    cw(ws, 1, 28)
    for c in range(2, len(months)+3):
        cw(ws, c, 14)


# ═══════════════════════════════════════════════════════════════
# MAIN — ENTRY POINT
# ═══════════════════════════════════════════════════════════════

def build_excel_report(df_monthly: pd.DataFrame, df_summary: pd.DataFrame,
                       output_path: str = None):
    """
    Main function.
    df_monthly  — kpi_monthly.csv se loaded DataFrame
    df_summary  — kpi_summary.csv se loaded DataFrame
    """
    # Summary ko Series mein convert karo (single row expected)
    if df_summary.empty:
        kpi_s = pd.Series(dtype=float)
    else:
        kpi_s = df_summary.iloc[0]

    wb = Workbook()

    print("  [1/8] Dashboard...")
    build_dashboard(wb, kpi_s, df_monthly)

    print("  [2/8] Monthly KPIs table...")
    build_monthly_kpi(wb, df_monthly)

    print("  [3/8] FY Summary...")
    build_fy_summary(wb, kpi_s)

    print("  [4/8] Revenue Analysis...")
    build_revenue_analysis(wb, df_monthly)

    print("  [5/8] Unit Economics...")
    build_unit_economics(wb, df_monthly, kpi_s)

    print("  [6/8] Customer Metrics...")
    build_customer_metrics(wb, df_monthly, kpi_s)

    print("  [7/8] P&L Statement...")
    build_pl(wb, df_monthly)

    print("  [8/8] Cash Flow...")
    build_cashflow(wb, df_monthly)

    # Output path
    if output_path is None:
        out_fname = config.get("output", {}).get("excel",
                    str(REPORT_DIR / "kpi_report.xlsx"))
        output_path = out_fname

    wb.save(output_path)
    print(f"\n  ✅  Excel report saved: {output_path}")
    return output_path


# ── Standalone run ─────────────────────────────────────────────
if __name__ == "__main__":
    import sys
    sys.path.insert(0, str(ROOT_DIR))

    monthly_path = KPI_DIR / "kpi_monthly.csv"
    summary_path = KPI_DIR / "kpi_summary.csv"

    if not monthly_path.exists():
        print(f"❌  {monthly_path} nahi mili — pehle kpi.py chalaao")
        sys.exit(1)
    if not summary_path.exists():
        print(f"❌  {summary_path} nahi mili — pehle kpi.py chalaao")
        sys.exit(1)

    df_monthly = pd.read_csv(monthly_path)
    df_summary = pd.read_csv(summary_path)

    print(f"\n{'='*55}")
    print(f"  EXCEL REPORT GENERATOR")
    print(f"  Company : {COMPANY}")
    print(f"  Months  : {len(df_monthly)}")
    print(f"{'='*55}\n")

    build_excel_report(df_monthly, df_summary)