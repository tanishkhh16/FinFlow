"""
kpi.py — engine/ folder mein jaayegi

Kaam:
  - output/master/ se saari master files lo
  - KPIs calculate karo
  - output/kpi/kpi_summary.csv aur kpi_monthly.csv banao

Usage:
  python engine/kpi.py
"""

import os
import json
import re
import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime
from collections import Counter

# ── Paths ──────────────────────────────────────────────────
ROOT_DIR   = Path(__file__).parent.parent
MASTER_DIR = ROOT_DIR / "output" / "master"
KPI_DIR    = ROOT_DIR / "output" / "kpi"

os.makedirs(KPI_DIR, exist_ok=True)

# ── Colors ─────────────────────────────────────────────────
GREEN  = "\033[92m"
YELLOW = "\033[93m"
RED    = "\033[91m"
BLUE   = "\033[94m"
RESET  = "\033[0m"

def ok(msg):     print(f"  {GREEN}✅  {msg}{RESET}")
def warn(msg):   print(f"  {YELLOW}⚠️   {msg}{RESET}")
def err(msg):    print(f"  {RED}❌  {msg}{RESET}")
def info(msg):   print(f"  {BLUE}ℹ️   {msg}{RESET}")
def header(msg): print(f"\n{'='*55}\n  {msg}\n{'='*55}")


# ═══════════════════════════════════════════════════════════
# HELPERS
# ═══════════════════════════════════════════════════════════

def clean_num(val) -> float:
    """
    Bullet-proof numeric cleaner.
    Handles: Rs. 210000 | 1,85,000 | 42,000 | 6500 ? | ₹85000 | INR 95000
    Returns 0.0 for empty/null. Returns 0.0 for genuine non-numeric (text labels).
    Never silently drops a real number.
    """
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        try:
            import math
            if math.isnan(val): return 0.0
        except: pass
        return float(val)

    s = str(val).strip()

    # Genuinely empty / null strings
    if s in ('', 'nan', 'None', 'NaT', 'NaN', '-', '--', 'N/A', 'n/a', 'NA'):
        return 0.0

    # Strip currency prefixes — order matters (Rs. before bare R)
    s = re.sub(r'(?i)\bRs\.?\s*', '', s)
    s = re.sub(r'(?i)\bINR\b',    '', s)
    s = re.sub(r'[₹\$£€]',        '', s)

    # Strip trailing junk: "6500 ?", "6500*", "6500 (approx)"
    s = re.sub(r'[\?\*\(\)~\s]+$', '', s)
    s = re.sub(r'(?i)\s*approx\s*$', '', s)

    # Remove commas — handles both Indian (1,85,000) and Western (185,000) formats
    s = s.replace(',', '').strip()

    try:
        return float(s)
    except ValueError:
        return 0.0


def _is_num(val) -> bool:
    try:
        float(str(val).replace(",", "").replace("₹", "").replace("$", "").strip())
        return True
    except:
        return False


def _detect_header(df_raw: pd.DataFrame) -> int:
    """Row 0-15 mein best header row dhundo"""
    best_row, best_score = 0, -1
    for i in range(min(15, len(df_raw))):
        row = df_raw.iloc[i].dropna()
        if len(row) < 2:
            continue
        total   = len(row)
        strings = sum(1 for v in row if isinstance(v, str) and not _is_num(str(v)))
        unique  = len(set(str(v).strip().lower() for v in row))
        score   = (strings / total) * 0.5 + (unique / total) * 0.3
        if score > best_score:
            best_score = score
            best_row   = i
    return best_row


def _to_month(val) -> str:
    """Kisi bhi date/month value ko YYYY-MM mein convert karo"""
    if pd.isna(val) or str(val).strip() in ("", "nan", "None", "NaT", "TOTAL"):
        return None
    s = str(val).strip()
    if re.match(r"^\d{4}-\d{2}$", s):       return s
    if re.match(r"^\d{4}-\d{2}-\d{2}$", s): return s[:7]
    for fmt in ["%b-%y", "%b-%Y", "%B-%y", "%B-%Y"]:
        try: return datetime.strptime(s, fmt).strftime("%Y-%m")
        except: continue
    for fmt in ["%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y"]:
        try: return datetime.strptime(s, fmt).strftime("%Y-%m")
        except: continue
    # Standalone month — placeholder, year baad mein inject hoga
    for fmt in ["%b", "%B"]:
        try:
            datetime.strptime(s, fmt)
            return f"__MONTH__{s}"
        except: continue
    try:
        parsed = pd.to_datetime(s)
        if parsed.year == 1: return None
        return parsed.strftime("%Y-%m")
    except: pass
    return None


def _resolve_standalone_months(series: pd.Series, all_data: pd.DataFrame) -> pd.Series:
    """
    __MONTH__Apr jaise placeholders ko YYYY-MM mein convert karo.
    Year — all_data ke sabhi month columns se majority year nikaalo.
    """
    # Saare known years collect karo
    known_years = []
    for col in all_data.columns:
        if col.strip().lower() in ["month", "period", "date"]:
            for val in all_data[col].dropna():
                c = _to_month(str(val))
                if c and not str(c).startswith("__MONTH__"):
                    try:
                        y = int(str(c)[:4])
                        if y > 1: known_years.append(y)
                    except: continue

    majority_year = (
        Counter(known_years).most_common(1)[0][0]
        if known_years else datetime.now().year
    )

    def fix(val):
        if pd.isna(val) or not str(val).startswith("__MONTH__"):
            return val
        mn = str(val).replace("__MONTH__", "")
        for fmt in ["%b", "%B"]:
            try:
                p = datetime.strptime(mn, fmt)
                return f"{majority_year}-{p.month:02d}"
            except: continue
        return None

    info(f"  Standalone months → year {majority_year} assign kiya")
    return series.apply(fix)


# ═══════════════════════════════════════════════════════════
# LOADERS
# ═══════════════════════════════════════════════════════════

def load_master(name: str) -> pd.DataFrame:
    """
    CSV ya XLSX master file load karo.
    XLSX ke liye _detect_header use karta hai — junk rows skip hoti hain.
    Saari sheets merge hoti hain, _sheet column se identify hoti hain.
    """
    csv_path  = MASTER_DIR / f"master_{name}.csv"
    xlsx_path = MASTER_DIR / f"master_{name}.xlsx"

    if csv_path.exists():
        df = pd.read_csv(csv_path)
        ok(f"master_{name}.csv loaded — {len(df)} rows")
        return df

    if xlsx_path.exists():
        xl  = pd.ExcelFile(xlsx_path)
        dfs = []
        for sheet in xl.sheet_names:
            # Header auto-detect — OPEX jaise sheets mein junk rows hoti hain
            df_raw  = pd.read_excel(xlsx_path, sheet_name=sheet,
                                    header=None, dtype=str, nrows=20)
            hdr_row = _detect_header(df_raw)
            df      = pd.read_excel(xlsx_path, sheet_name=sheet,
                                    header=hdr_row)
            df = df.dropna(how="all").dropna(axis=1, how="all")
            df.columns = [str(c).strip() for c in df.columns]
            df["_sheet"] = sheet
            dfs.append(df)
            ok(f"  Sheet '{sheet}' — {len(df)} rows (hdr_row={hdr_row})")

        merged = pd.concat(dfs, ignore_index=True)
        ok(f"master_{name}.xlsx — {len(xl.sheet_names)} sheets, {len(merged)} rows total")
        return merged

    warn(f"master_{name} — file nahi mili")
    return pd.DataFrame()


# ═══════════════════════════════════════════════════════════
# EXPENSE HELPERS
# ═══════════════════════════════════════════════════════════

def get_monthly_totals(exp: pd.DataFrame, sheet_type: str) -> pd.Series:
    """
    COGS ya OPEX sheet se monthly totals nikalo.

    Key fixes vs purana code:
    1. Month standardize — Apr/Apr-23/2023-04-01 sab handle
    2. Standalone months ke liye file-level se year infer
    3. num_cols — sirf is sheet ke non-NaN columns (concat ke baad
       dusri sheet ke columns NaN hote hain — unhe skip karo)
    """

    # ── Sheet filter ──────────────────────────────────────
    sheet_col = next(
        (c for c in exp.columns if c.strip().lower() == "_sheet"), None
    )
    if sheet_col is None:
        warn("_sheet column nahi mila")
        return pd.Series(dtype=float)

    sheet_df = exp[exp[sheet_col].astype(str).str.strip().str.lower()==sheet_type.strip().lower()].copy()
    if sheet_df.empty:
        warn(f"Sheet '{sheet_type}' — koi data nahi")
        return pd.Series(dtype=float)

    # ── Month column ──────────────────────────────────────
    month_col = next(
        (c for c in sheet_df.columns
         if c.strip().lower() in ["month", "period", "date"]),
        None
    )
    if not month_col:
        warn(f"Month column nahi mila in {sheet_type}")
        return pd.Series(dtype=float)

    # ── Month standardize ─────────────────────────────────
    sheet_df["_month_conv"] = sheet_df[month_col].apply(_to_month)

    # Standalone months (Apr, May) → year inject
    if sheet_df["_month_conv"].str.startswith("__MONTH__", na=False).any():
        sheet_df["_month_conv"] = _resolve_standalone_months(
            sheet_df["_month_conv"], exp
        )

    # TOTAL row aur invalid months drop
    sheet_df = sheet_df[sheet_df["_month_conv"].notna()].copy()
    if sheet_df.empty:
        warn(f"{sheet_type} — koi valid month row nahi")
        return pd.Series(dtype=float)

    # ── Numeric columns — SIRF is sheet ke valid columns ──
    # concat ke baad dusri sheet ke columns NaN hote hain
    # jaise OPEX rows mein 'Total COGS' NaN hoga — skip karo
    skip = {month_col, sheet_col, "_month_conv"}
    num_cols = [
        c for c in sheet_df.columns
        if c not in skip
        and pd.to_numeric(sheet_df[c], errors="coerce").notna().any()
    ]

    if not num_cols:
        warn(f"{sheet_type} — koi numeric column nahi mila")
        return pd.Series(dtype=float)

    # Total column prefer karo agar available ho
    total_col = next(
        (c for c in num_cols if "total" in str(c).lower()), None
    )

    if total_col:
        sheet_df["_total"] = pd.to_numeric(
            sheet_df[total_col], errors="coerce"
        ).fillna(0)
        info(f"  {sheet_type}: '{total_col}' column use kiya")
    else:
        sheet_df["_total"] = sheet_df[num_cols].apply(
            lambda row: sum(clean_num(v) for v in row), axis=1
        )
        info(f"  {sheet_type}: {len(num_cols)} columns sum kiye — {num_cols}")

    result = sheet_df.set_index("_month_conv")["_total"]
    result = result[~result.index.duplicated(keep="last")]
    ok(f"{sheet_type} totals — {len(result)} months, sum=₹{result.sum():,.0f}")
    return result


# ═══════════════════════════════════════════════════════════
# MAIN KPI CALCULATOR
# ═══════════════════════════════════════════════════════════

def calculate_kpis():
    header("LOADING MASTER FILES")

    rev  = load_master("revenue")
    cust = load_master("customers")
    exp  = load_master("expenses")
    cf   = load_master("cash_flow")
    bs   = load_master("balance_sheet")

    # ── Revenue ───────────────────────────────────────────
    header("PROCESSING REVENUE")
    if rev.empty:
        err("Revenue file nahi mili — KPI incomplete hoga")
        return

    rev["month"]            = rev["month"].astype(str).str.strip()
    rev["total_revenue"]    = rev["total_revenue"].apply(clean_num)
    rev["paid_revenue"]     = rev["paid_revenue"].apply(clean_num)     if "paid_revenue"     in rev.columns else rev["total_revenue"]
    rev["partial_revenue"]  = rev["partial_revenue"].apply(clean_num)  if "partial_revenue"  in rev.columns else pd.Series(0, index=rev.index)
    rev["not_paid_revenue"] = rev["not_paid_revenue"].apply(clean_num) if "not_paid_revenue" in rev.columns else pd.Series(0, index=rev.index)
    rev["net_mrr"]          = rev.get("net_mrr",    pd.Series(0, index=rev.index)).apply(clean_num)
    rev["arr"]              = rev.get("arr",         pd.Series(0, index=rev.index)).apply(clean_num)
    rev["new_mrr"]          = rev.get("new_mrr",     pd.Series(0, index=rev.index)).apply(clean_num)
    rev["churned_mrr"]      = rev.get("churned_mrr", pd.Series(0, index=rev.index)).apply(clean_num)
    ok(f"Revenue — {len(rev)} months")
    ok(f"  Paid Revenue    : ₹{rev['paid_revenue'].sum():>12,.0f}")
    ok(f"  Partial Revenue : ₹{rev['partial_revenue'].sum():>12,.0f}")
    ok(f"  Pending Revenue : ₹{rev['not_paid_revenue'].sum():>12,.0f}")

    # ── Customers ─────────────────────────────────────────
    header("PROCESSING CUSTOMERS")
    if not cust.empty:
        cust["month"]             = cust["month"].astype(str).str.strip()
        cust["new_customers"]     = cust["new_customers"].apply(clean_num)
        cust["churned_customers"] = cust["churned_customers"].apply(clean_num)
        cust["end_customers"]     = cust["end_customers"].apply(clean_num)
        cust["beg_customers"]     = cust["beg_customers"].apply(clean_num)
        cust["churn_rate_pct"]    = cust["churn_rate_pct"].apply(clean_num)
        cust["net_mrr"]           = cust["net_mrr"].apply(clean_num)
        ok(f"Customers — {len(cust)} months")
    else:
        warn("Customers file nahi mili")

    # ── Expenses — COGS + OPEX monthly totals ─────────────
    header("PROCESSING EXPENSES")
    cogs_monthly = pd.Series(dtype=float)
    opex_monthly = pd.Series(dtype=float)

    if not exp.empty and "_sheet" in exp.columns:
        cogs_monthly = get_monthly_totals(exp, "COGS")
        opex_monthly = get_monthly_totals(exp, "OPEX")
    else:
        warn("Expenses file nahi mili ya _sheet column missing")

    # ── Cash Flow ─────────────────────────────────────────
    header("PROCESSING CASH FLOW")
    closing_balance = pd.Series(dtype=float)
    burn_rate       = pd.Series(dtype=float)

    if not cf.empty:
        if "month" in cf.columns:
            cf["month"] = cf["month"].astype(str).str.strip()

        close_col = next(
            (c for c in cf.columns
             if any(x in c.lower() for x in ["closing", "balance"])),
            None
        )
        debit_col = next(
            (c for c in cf.columns
             if any(x in c.lower() for x in ["debit", "dr", "withdrawal", "outflow"])),
            None
        )

        if close_col and "month" in cf.columns:
            cf["_closing"] = cf[close_col].apply(clean_num)
            closing_balance = cf.groupby("month")["_closing"].last()
            ok(f"Closing balance — {len(closing_balance)} months")

        if debit_col and "month" in cf.columns:
            cf["_debit"] = cf[debit_col].apply(clean_num)
            burn_rate = cf.groupby("month")["_debit"].sum()
            ok(f"Burn rate — {len(burn_rate)} months")
    else:
        warn("Cash flow file nahi mili")

    # ═══════════════════════════════════════════════════════
    # MONTHLY KPI TABLE
    # ═══════════════════════════════════════════════════════
    header("CALCULATING MONTHLY KPIs")

    months   = sorted(rev["month"].unique())
    rows     = []
    prev_mrr = 0.0

    for month in months:
        r = rev[rev["month"] == month].iloc[0] if month in rev["month"].values else {}

        total_revenue = clean_num(r.get("total_revenue", 0))
        net_mrr       = clean_num(r.get("net_mrr",       0))
        arr           = clean_num(r.get("arr",            0))
        new_mrr       = clean_num(r.get("new_mrr",        0))
        churned_mrr   = clean_num(r.get("churned_mrr",    0))

        # Customers
        c_row = {}
        if not cust.empty and month in cust["month"].values:
            c_row = cust[cust["month"] == month].iloc[0]

        new_customers     = clean_num(c_row.get("new_customers",     0))
        churned_customers = clean_num(c_row.get("churned_customers", 0))
        end_customers     = clean_num(c_row.get("end_customers",     0))
        beg_customers     = clean_num(c_row.get("beg_customers",     0))
        churn_rate_pct    = clean_num(c_row.get("churn_rate_pct",    0))

        # COGS + OPEX
        total_cogs = clean_num(cogs_monthly.get(month, 0))
        total_opex = clean_num(opex_monthly.get(month, 0))

        # Gross Profit & Margin
        gross_profit     = total_revenue - total_cogs
        gross_margin_pct = round(
            (gross_profit / total_revenue * 100) if total_revenue > 0 else 0.0, 2
        )

        # Operating Profit & Net Margin
        operating_profit = gross_profit - total_opex
        net_margin_pct   = round(
            (operating_profit / total_revenue * 100) if total_revenue > 0 else 0.0, 2
        )

        # MoM MRR Growth
        mom_growth_pct = round(
            ((net_mrr - prev_mrr) / prev_mrr * 100) if prev_mrr > 0 else 0.0, 2
        )
        prev_mrr = net_mrr

        # LTV = Avg MRR per customer / Monthly churn rate
        fy_monthly_churn = (
    cust["churned_customers"].sum() / cust["beg_customers"].sum()
    if not cust.empty and cust["beg_customers"].sum() > 0 else 0.031
)
        avg_mrr_per_cust = (net_mrr / end_customers) if end_customers > 0 else 0
        # print(f"Month {month} — Net MRR: ₹{net_mrr:,.0f}, End Customers: {end_customers}, Avg MRR/Customer: ₹{avg_mrr_per_cust:,.0f}, Monthly Churn Rate: {fy_monthly_churn*100:.2f}%")
        monthly_churn    = churn_rate_pct / 100
        ltv =(
    avg_mrr_per_cust / fy_monthly_churn if fy_monthly_churn > 0 else 0.0, 0
)
        
        # CAC = Sales & Marketing cost / New customers
        cac_cost = 0.0
        if not exp.empty and "_sheet" in exp.columns:
            opex_df = exp[exp["_sheet"] == "OPEX"].copy()
            if not opex_df.empty:
                month_col = next(
                    (c for c in opex_df.columns
                     if c.strip().lower() in ["month", "period", "date"]), None
                )
                if month_col:
                    # Month standardize karke match karo
                    opex_df["_mc"] = opex_df[month_col].apply(_to_month)
                    if opex_df["_mc"].str.startswith("__MONTH__", na=False).any():
                        opex_df["_mc"] = _resolve_standalone_months(
                            opex_df["_mc"], exp
                        )
                    opex_month = opex_df[opex_df["_mc"] == month]
                    sales_cols = [
                        c for c in opex_df.columns
                        if any(x in c.lower() for x in [ "marketing", "commission"])
                        and "salary" not in c.lower()
                        and c not in [month_col, "_sheet", "_mc"]
                    ]
                    if not opex_month.empty and sales_cols:
                        cac_cost = sum(
                            clean_num(opex_month[c].values[0]) for c in sales_cols
                        )

        cac           = round(cac_cost / new_customers if new_customers > 0 else 0.0, 0)

        ltv_cac_ratio = round(ltv / cac if cac > 0 else 0.0, 2)
        cac_payback   = round(
            cac / avg_mrr_per_cust if avg_mrr_per_cust > 0 else 0.0, 1
        )

        # Runway
        cash_balance  = clean_num(closing_balance.get(month, 0))
        monthly_burn  = clean_num(burn_rate.get(month, 0))
        runway_months = round(
            cash_balance / monthly_burn if monthly_burn > 0 else 0.0, 1
        )

        rows.append({
            "month":              month,
            "total_revenue":      round(total_revenue,                              0),
            "paid_revenue":       round(clean_num(r.get("paid_revenue",     0)),    0),
            "partial_revenue":    round(clean_num(r.get("partial_revenue",  0)),    0),
            "not_paid_revenue":   round(clean_num(r.get("not_paid_revenue", 0)),    0),
            "net_mrr":            round(net_mrr,                                    0),
            "arr":                round(arr,                                         0),
            "new_mrr":            round(new_mrr,                                    0),
            "churned_mrr":        round(churned_mrr,                                0),
            "new_customers":      int(new_customers),
            "beg_customers":     int(beg_customers),
            "churned_customers":  int(churned_customers),
            "end_customers":      int(end_customers),
            "churn_rate_pct":     churn_rate_pct,
            "total_cogs":         round(total_cogs,                                 0),
            "gross_profit":       round(gross_profit,                               0),
            "gross_margin_pct":   gross_margin_pct,
            "total_opex":         round(total_opex,                                 0),
            "operating_profit":   round(operating_profit,                           0),
            "net_margin_pct":     net_margin_pct,
            "mom_growth_pct":     mom_growth_pct,
            "ltv":                ltv,
            "cac":                cac,
            "ltv_cac_ratio":      ltv_cac_ratio,
            "cac_payback_months": cac_payback,
            "cash_balance":       round(cash_balance,                               0),
            "burn_rate":          round(monthly_burn,                                0),
            "runway_months":      runway_months,
        })

    df_kpi = pd.DataFrame(rows)
    ok(f"Monthly KPIs — {len(df_kpi)} months calculated")

    # ═══════════════════════════════════════════════════════
    # FY SUMMARY
    # ═══════════════════════════════════════════════════════
    header("CALCULATING FY SUMMARY")

    last = df_kpi.iloc[-1] if not df_kpi.empty else {}

    summary = {
        "metric":                   "FY 2023-24",
        "total_revenue":            round(df_kpi["total_revenue"].sum(),       0),
        "total_paid_revenue":       round(df_kpi["paid_revenue"].sum(),        0),
        "total_partial_revenue":    round(df_kpi["partial_revenue"].sum(),     0),
        "total_pending_revenue":    round(df_kpi["not_paid_revenue"].sum(),    0),
        "total_cogs":               round(df_kpi["total_cogs"].sum(),          0),
        "total_opex":               round(df_kpi["total_opex"].sum(),          0),
        "total_gross_profit":       round(df_kpi["gross_profit"].sum(),        0),
        "total_operating_profit":   round(df_kpi["operating_profit"].sum(),    0),
        "avg_gross_margin_pct": round(df_kpi["gross_profit"].sum() / df_kpi["total_revenue"].sum() * 100, 2) if df_kpi["total_revenue"].sum() > 0 else 0,
        "avg_net_margin_pct": round(df_kpi["operating_profit"].sum() / df_kpi["total_revenue"].sum() * 100, 2) if df_kpi["total_revenue"].sum() > 0 else 0,
        "final_net_mrr":            round(last.get("net_mrr",           0),    0),
        "final_arr":                round(last.get("arr",                0),    0),
        "total_new_customers":      int(df_kpi["new_customers"].sum()),
        "total_churned_customers":  int(df_kpi["churned_customers"].sum()),
        "final_end_customers":      int(last.get("end_customers",        0)),
        "avg_monthly_churn_rate_pct": round(df_kpi["churned_customers"].sum()/ df_kpi["beg_customers"].sum() * 100, 2),
        "avg_annual_churn_rate_pct": round(df_kpi["churned_customers"].sum() /df_kpi["new_customers"].sum() * 100, 2),
        "avg_ltv":                  round(df_kpi["ltv"].mean(),                0),
        "avg_cac":                  round(df_kpi["cac"].mean(),                0),
        "avg_ltv_cac_ratio":        round(df_kpi["ltv_cac_ratio"].mean(),      2),
        "avg_cac_payback_months":   round(df_kpi["cac_payback_months"].mean(), 1),
        "avg_mom_growth_pct":       round(df_kpi["mom_growth_pct"].mean(),     2),
    }

    df_summary = pd.DataFrame([summary])

    # ═══════════════════════════════════════════════════════
    # SAVE
    # ═══════════════════════════════════════════════════════
    header("SAVING KPI FILES")

    kpi_monthly_path = KPI_DIR / "kpi_monthly.csv"
    df_kpi.to_csv(kpi_monthly_path, index=False)
    ok(f"kpi_monthly.csv saved — {len(df_kpi)} months, {len(df_kpi.columns)} KPIs")

    kpi_summary_path = KPI_DIR / "kpi_summary.csv"
    df_summary.to_csv(kpi_summary_path, index=False)
    ok(f"kpi_summary.csv saved")

    # ═══════════════════════════════════════════════════════
    # TERMINAL PRINT
    # ═══════════════════════════════════════════════════════
    header("KPI RESULTS")

    print(f"\n  {'Month':<10} {'Paid Rev':>10} {'Partial':>10} {'Pending':>10} {'Gross%':>8} "
          f"{'Net%':>8} {'Net MRR':>10} {'Churn%':>8} {'LTV:CAC':>8}")
    print(f"  {'─'*85}")

    for _, row in df_kpi.iterrows():
        print(f"  {str(row['month']):<10} "
              f"₹{row['paid_revenue']:>8,.0f} "
              f"₹{row['partial_revenue']:>8,.0f} "
              f"₹{row['not_paid_revenue']:>8,.0f} "
              f"{row['gross_margin_pct']:>7.1f}% "
              f"{row['net_margin_pct']:>7.1f}% "
              f"₹{row['net_mrr']:>8,.0f} "
              f"{row['churn_rate_pct']:>7.1f}% "
              f"{row['ltv_cac_ratio']:>7.1f}x")

    print(f"  {'─'*85}")
    print(f"\n  📊 FY SUMMARY:")
    print(f"  {'─'*45}")
    print(f"  Total Revenue (Paid)   : ₹{summary['total_paid_revenue']:>12,.0f}")
    print(f"  Total Partial Revenue  : ₹{summary['total_partial_revenue']:>12,.0f}")
    print(f"  Total Pending Revenue  : ₹{summary['total_pending_revenue']:>12,.0f}")
    print(f"  Total COGS             : ₹{summary['total_cogs']:>12,.0f}")
    print(f"  Total OPEX             : ₹{summary['total_opex']:>12,.0f}")
    print(f"  Gross Profit           : ₹{summary['total_gross_profit']:>12,.0f}")
    print(f"  Operating Profit       : ₹{summary['total_operating_profit']:>12,.0f}")
    print(f"  Avg Gross Margin       :  {summary['avg_gross_margin_pct']:>11.1f}%")
    print(f"  Avg Net Margin         :  {summary['avg_net_margin_pct']:>11.1f}%")
    print(f"  Final ARR              : ₹{summary['final_arr']:>12,.0f}")
    print(f"  Final Net MRR          : ₹{summary['final_net_mrr']:>12,.0f}")
    print(f"  New Customers          :  {summary['total_new_customers']:>12}")
    print(f"  Churned Customers      :  {summary['total_churned_customers']:>12}")
    print(f"  Avg Monthly Churn Rate :  {summary['avg_monthly_churn_rate_pct']:>11.1f}%")
    print(f"  Avg Annual Churn Rate  :  {summary['avg_annual_churn_rate_pct']:>11.1f}%")
    print(f"  Avg LTV                : ₹{summary['avg_ltv']:>12,.0f}")
    print(f"  Avg CAC                : ₹{summary['avg_cac']:>12,.0f}")
    print(f"  Avg LTV:CAC            :  {summary['avg_ltv_cac_ratio']:>11.1f}x")
    print(f"  CAC Payback            :  {summary['avg_cac_payback_months']:>10.1f} months")
    print(f"  {'─'*45}")
    print(f"\n  ➡️  Ab report generate karo\n")

    return df_kpi, df_summary


if __name__ == "__main__":
    calculate_kpis()