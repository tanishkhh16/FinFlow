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
import re
import pandas as pd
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
    Returns 0.0 for empty/null.
    """
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        try:
            import math
            if math.isnan(val): return 0.0
        except:
            pass
        return float(val)

    s = str(val).strip()

    if s in ('', 'nan', 'None', 'NaT', 'NaN', '-', '--', 'N/A', 'n/a', 'NA'):
        return 0.0

    s = re.sub(r'(?i)\bRs\.?\s*', '', s)
    s = re.sub(r'(?i)\bINR\b',    '', s)
    s = re.sub(r'[₹\$£€]',        '', s)
    s = re.sub(r'[\?\*\(\)~\s]+$', '', s)
    s = re.sub(r'(?i)\s*approx\s*$', '', s)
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
    for fmt in ["%b", "%B"]:
        try:
            datetime.strptime(s, fmt)
            return f"__MONTH__{s}"
        except: continue
    try:
        parsed = pd.to_datetime(s)
        if parsed.year == 1: return None
        return parsed.strftime("%Y-%m")
    except:
        pass
    return None


def _resolve_standalone_months(series: pd.Series, all_data: pd.DataFrame) -> pd.Series:
    """__MONTH__Apr jaise placeholders ko YYYY-MM mein convert karo."""
    known_years = []
    for col in all_data.columns:
        if col.strip().lower() in ["month", "period", "date"]:
            for val in all_data[col].dropna():
                c = _to_month(str(val))
                if c and not str(c).startswith("__MONTH__"):
                    try:
                        y = int(str(c)[:4])
                        if y > 1: known_years.append(y)
                    except:
                        continue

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
            except:
                continue
        return None

    info(f"  Standalone months → year {majority_year} assign kiya")
    return series.apply(fix)


# ═══════════════════════════════════════════════════════════
# LOADERS
# ═══════════════════════════════════════════════════════════

def load_master(name: str) -> pd.DataFrame:
    """
    CSV ya XLSX master file load karo.
    XLSX ke liye saari sheets merge hoti hain, _sheet column se identify hoti hain.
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
    """COGS ya OPEX sheet se monthly totals nikalo."""

    sheet_col = next(
        (c for c in exp.columns if c.strip().lower() == "_sheet"), None
    )
    if sheet_col is None:
        warn("_sheet column nahi mila")
        return pd.Series(dtype=float)

    sheet_df = exp[
        exp[sheet_col].astype(str).str.strip().str.lower() == sheet_type.strip().lower()
    ].copy()

    if sheet_df.empty:
        warn(f"Sheet '{sheet_type}' — koi data nahi")
        return pd.Series(dtype=float)

    month_col = next(
        (c for c in sheet_df.columns
         if c.strip().lower() in ["month", "period", "date"]),
        None
    )
    if not month_col:
        warn(f"Month column nahi mila in {sheet_type}")
        return pd.Series(dtype=float)

    sheet_df["_month_conv"] = sheet_df[month_col].apply(_to_month)

    if sheet_df["_month_conv"].str.startswith("__MONTH__", na=False).any():
        sheet_df["_month_conv"] = _resolve_standalone_months(
            sheet_df["_month_conv"], exp
        )

    sheet_df = sheet_df[sheet_df["_month_conv"].notna()].copy()
    if sheet_df.empty:
        warn(f"{sheet_type} — koi valid month row nahi")
        return pd.Series(dtype=float)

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
        # Raw float — round nahi karo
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

    # ── FY-level churn — loop se pehle calculate karo ─────
    # Stable rate — monthly zeros se affect nahi hogi
    fy_monthly_churn = (
        cust["churned_customers"].sum() / cust["beg_customers"].sum()
        if not cust.empty and cust["beg_customers"].sum() > 0
        else 0.0
    )
    info(f"FY Monthly Churn Rate: {fy_monthly_churn * 100:.4f}%")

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

        # COGS + OPEX — raw float, round nahi
        total_cogs = clean_num(cogs_monthly.get(month, 0))
        total_opex = clean_num(opex_monthly.get(month, 0))

        # Gross Profit & Margin — raw float
        gross_profit     = total_revenue - total_cogs
        gross_margin_pct = (gross_profit / total_revenue * 100) if total_revenue > 0 else 0.0

        # Operating Profit & Net Margin — raw float
        operating_profit = gross_profit - total_opex
        net_margin_pct   = (operating_profit / total_revenue * 100) if total_revenue > 0 else 0.0

        # MoM MRR Growth — raw float
        mom_growth_pct = ((net_mrr - prev_mrr) / prev_mrr * 100) if prev_mrr > 0 else 0.0
        prev_mrr = net_mrr

        # ── LTV ────────────────────────────────────────────
        # FIX 1: tuple bug hataya — sirf float return hogi
        # FIX 2: round hataya — raw float
        # FIX 3: fy_monthly_churn use karo — stable FY rate
        avg_mrr_per_cust = (net_mrr / end_customers) if end_customers > 0 else 0.0
        ltv = avg_mrr_per_cust / fy_monthly_churn if fy_monthly_churn > 0 else 0.0

        # ── CAC — Marketing + Commission / New customers ───
        cac_cost = 0.0
        if not exp.empty and "_sheet" in exp.columns:
            opex_df = exp[exp["_sheet"] == "OPEX"].copy()
            if not opex_df.empty:
                month_col = next(
                    (c for c in opex_df.columns
                     if c.strip().lower() in ["month", "period", "date"]), None
                )
                if month_col:
                    opex_df["_mc"] = opex_df[month_col].apply(_to_month)
                    if opex_df["_mc"].str.startswith("__MONTH__", na=False).any():
                        opex_df["_mc"] = _resolve_standalone_months(
                            opex_df["_mc"], exp
                        )
                    opex_month = opex_df[opex_df["_mc"] == month]
                    sales_cols = [
                        c for c in opex_df.columns
                        if any(x in c.lower() for x in ["marketing", "commission"])
                        and "salary" not in c.lower()
                        and c not in [month_col, "_sheet", "_mc"]
                    ]
                    if not opex_month.empty and sales_cols:
                        cac_cost = sum(
                            clean_num(opex_month[c].values[0]) for c in sales_cols
                        )

        # Raw float — round nahi
        cac           = cac_cost / new_customers if new_customers > 0 else 0.0
        ltv_cac_ratio = ltv / cac if cac > 0 else 0.0
        cac_payback   = cac / avg_mrr_per_cust if avg_mrr_per_cust > 0 else 0.0

        # Runway
        cash_balance  = clean_num(closing_balance.get(month, 0))
        monthly_burn  = clean_num(burn_rate.get(month, 0))
        runway_months = cash_balance / monthly_burn if monthly_burn > 0 else 0.0

        # Raw floats store karo — sirf int() jahan customer count hai
        rows.append({
            "month":              month,
            "total_revenue":      total_revenue,
            "paid_revenue":       clean_num(r.get("paid_revenue",     0)),
            "partial_revenue":    clean_num(r.get("partial_revenue",  0)),
            "not_paid_revenue":   clean_num(r.get("not_paid_revenue", 0)),
            "net_mrr":            net_mrr,
            "arr":                arr,
            "new_mrr":            new_mrr,
            "churned_mrr":        churned_mrr,
            "new_customers":      int(new_customers),
            "beg_customers":      int(beg_customers),
            "churned_customers":  int(churned_customers),
            "end_customers":      int(end_customers),
            "churn_rate_pct":     churn_rate_pct,
            "total_cogs":         total_cogs,
            "gross_profit":       gross_profit,
            "gross_margin_pct":   gross_margin_pct,
            "total_opex":         total_opex,
            "operating_profit":   operating_profit,
            "net_margin_pct":     net_margin_pct,
            "mom_growth_pct":     mom_growth_pct,
            "ltv":                ltv,
            "cac":                cac,
            "ltv_cac_ratio":      ltv_cac_ratio,
            "cac_payback_months": cac_payback,
            "cash_balance":       cash_balance,
            "burn_rate":          monthly_burn,
            "runway_months":      runway_months,
        })

    df_kpi = pd.DataFrame(rows)
    ok(f"Monthly KPIs — {len(df_kpi)} months calculated")

    # ═══════════════════════════════════════════════════════
    # FY SUMMARY — sirf yahan round karo
    # ═══════════════════════════════════════════════════════
    header("CALCULATING FY SUMMARY")

    last = df_kpi.iloc[-1] if not df_kpi.empty else {}

    # Helper — last non-zero value (stock/rate metrics ke liye)
    def last_nonzero(col):
        s = df_kpi[df_kpi[col] > 0][col]
        return s.iloc[-1] if not s.empty else 0.0

    total_revenue_sum  = df_kpi["total_revenue"].sum()
    total_gross_profit = df_kpi["gross_profit"].sum()
    total_op_profit    = df_kpi["operating_profit"].sum()

    # CAC — FY weighted average (total marketing+commission / total new customers)
    # FIX: last month ka CAC nahi — poore saal ka weighted average
    total_cac_cost = df_kpi["cac"].multiply(df_kpi["new_customers"]).sum()
    total_new_cust = df_kpi["new_customers"].sum()
    fy_avg_cac     = total_cac_cost / total_new_cust if total_new_cust > 0 else 0.0

    # LTV — last non-zero value (mature state represent karta hai)
    fy_avg_ltv = last_nonzero("ltv")

    # Final MRR per customer (CAC payback ke liye)
    final_end_cust = int(last.get("end_customers", 0))
    final_net_mrr  = clean_num(last.get("net_mrr", 0))
    mrr_per_cust   = final_net_mrr / final_end_cust if final_end_cust > 0 else 0.0

    summary = {
        "metric":                     "FY 2023-24",

        # ── Revenue — flow metrics (sum) ──
        "total_revenue":              round(total_revenue_sum,                    0),
        "total_paid_revenue":         round(df_kpi["paid_revenue"].sum(),         0),
        "total_partial_revenue":      round(df_kpi["partial_revenue"].sum(),      0),
        "total_pending_revenue":      round(df_kpi["not_paid_revenue"].sum(),     0),

        # ── Expenses — flow metrics (sum) ──
        "total_cogs":                 round(df_kpi["total_cogs"].sum(),           0),
        "total_opex":                 round(df_kpi["total_opex"].sum(),           0),
        "total_gross_profit":         round(total_gross_profit,                   0),
        "total_operating_profit":     round(total_op_profit,                      0),

        # ── Margins — weighted (total se calculate, monthly average nahi) ──
        "avg_gross_margin_pct":       round(total_gross_profit / total_revenue_sum * 100, 2) if total_revenue_sum > 0 else 0.0,
        "avg_net_margin_pct":         round(total_op_profit    / total_revenue_sum * 100, 2) if total_revenue_sum > 0 else 0.0,

        # ── SaaS — stock metrics (last value) ──
        "final_net_mrr":              round(final_net_mrr,                        0),
        "final_arr":                  round(clean_num(last.get("arr", 0)),        0),
        "final_end_customers":        final_end_cust,

        # ── Customers — flow metrics (sum) ──
        "total_new_customers":        int(df_kpi["new_customers"].sum()),
        "total_churned_customers":    int(df_kpi["churned_customers"].sum()),

        # ── Churn — weighted calculation ──
        "avg_monthly_churn_rate_pct": round(
            df_kpi["churned_customers"].sum() / df_kpi["beg_customers"].sum() * 100, 2
        ) if df_kpi["beg_customers"].sum() > 0 else 0.0,
        "avg_annual_churn_rate_pct":  round(
            df_kpi["churned_customers"].sum() / df_kpi["new_customers"].sum() * 100, 2
        ) if df_kpi["new_customers"].sum() > 0 else 0.0,

        # ── Unit Economics ──
        "avg_ltv":                    round(fy_avg_ltv,  0),
        "avg_cac":                    round(fy_avg_cac,  0),
        # LTV:CAC aur CAC Payback — neeche recalculate honge sahi values se
        "avg_ltv_cac_ratio":          0.0,
        "avg_cac_payback_months":     0.0,

        # ── Growth ──
        "avg_mom_growth_pct":         round(df_kpi["mom_growth_pct"].mean(), 2),
    }

    # LTV:CAC — sahi values se calculate karo (dict close hone ke baad)
    summary["avg_ltv_cac_ratio"] = round(
        summary["avg_ltv"] / summary["avg_cac"]
        if summary["avg_cac"] > 0 else 0.0, 2
    )

    # CAC Payback — avg CAC / avg MRR per customer (end of year)
    summary["avg_cac_payback_months"] = round(
        summary["avg_cac"] / mrr_per_cust
        if mrr_per_cust > 0 else 0.0, 1
    )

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
    # TERMINAL PRINT — format string se round, data raw rakha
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