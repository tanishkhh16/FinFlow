"""
convert.py — engine/ folder mein jaayegi

Kaam:
  - output/clean/ se saari clean CSV files lo
  - Monthly basis pe aggregate karo
  - output/master/ mein 5 master files banao

File Loading Priority:
  1. output/clean/clean_{type}.xlsx — clean XLSX (multiple sheets)
  2. output/clean/clean_{type}.csv  — clean CSV
  3. input/{type}.xlsx              — raw Excel (multiple sheets)
  4. input/{type}.csv               — raw CSV

File Saving Logic:
  - Multiple sheets thi → XLSX (same sheet names preserve)
  - Single sheet        → CSV

Usage:
  python engine/convert.py
"""

import os
import json
import re
import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime

# ── Paths ──────────────────────────────────────────────────
ROOT_DIR    = Path(__file__).parent.parent
CONFIG_PATH = ROOT_DIR / "config.json"
CLEAN_DIR   = ROOT_DIR / "output" / "clean"
MASTER_DIR  = ROOT_DIR / "output" / "master"
INPUT_DIR   = ROOT_DIR / "input"

os.makedirs(MASTER_DIR, exist_ok=True)

with open(CONFIG_PATH, "r") as f:
    config = json.load(f)

# ── Terminal Colors ────────────────────────────────────────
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

def to_month(date_str) -> str:
    """Kisi bhi date string ko YYYY-MM mein convert karo"""
    if pd.isna(date_str) or str(date_str).strip() in ("", "nan", "None", "NaT"):
        return None
    s = str(date_str).strip()

    if re.match(r"^\d{4}-\d{2}$", s):
        return s
    if re.match(r"^\d{4}-\d{2}-\d{2}$", s):
        return s[:7]

    for fmt in ["%b-%y", "%b-%Y", "%B-%y", "%B-%Y"]:
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m")
        except:
            continue

    for fmt in ["%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y",
                "%b %d, %Y", "%B %d, %Y", "%d-%m-%y", "%d/%m/%y"]:
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m")
        except:
            continue

    try:
        return pd.to_datetime(s).strftime("%Y-%m")
    except:
        pass

    return None


def clean_num(val) -> float:
    """
    Bullet-proof numeric cleaner — cleaner.py ke parse_number() ke saath sync.

    Handles:
      Rs. 210000 | Rs.210000 | RS210000 | ₹85000 | INR 95000 | INR95000
      1,85,000 | 185,000 | 6500? | ~6500 | approx 6500
      (1500) → -1500 | $1500 | £1500 | €1500 | 210000/-

    Returns 0.0 for empty/null (KPI calculations ke liye safe default).
    """
    import math

    if val is None:
        return 0.0

    if isinstance(val, (int, float)):
        try:
            if math.isnan(val):
                return 0.0
        except:
            pass
        return float(val)

    s = str(val).strip()

    # Null/empty strings
    if s in ("", "nan", "None", "NaT", "NaN", "-", "--", "N/A", "n/a", "NA",
             "nil", "null", "?"):
        return 0.0

    # (1500) → -1500  accounting negative format
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]

    # ── Currency strip — \b hataya, Rs.210000 bhi handle hoga ──
    s = re.sub(r"(?i)Rs\.?\s*",  "", s)
    s = re.sub(r"(?i)INR\s*",    "", s)
    s = re.sub(r"(?i)USD\s*",    "", s)
    s = re.sub(r"(?i)GBP\s*",    "", s)
    s = re.sub(r"(?i)EUR\s*",    "", s)
    s = re.sub(r"[₹\$£€¥]",      "", s)

    # Trailing /- format: "210000/-" → "210000"
    s = re.sub(r"/-\s*$", "", s)

    # Junk words
    s = re.sub(r"(?i)(approx\.?|approximately|circa|est\.?)\s*", "", s)
    s = re.sub(r"[\?\*~]+", "", s)

    # Commas — Indian + Western format
    s = s.replace(",", "").strip()

    try:
        return float(s)
    except ValueError:
        # Last resort — mixed string se pehla number nikalo
        match = re.search(r"-?\d+\.?\d*", s)
        if match:
            try:
                return float(match.group())
            except:
                pass

    return 0.0


def _is_num(val: str) -> bool:
    try:
        float(str(val).replace(",","").replace("₹","").replace("$","").strip())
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
        strings = sum(1 for v in row
                      if isinstance(v, str) and not _is_num(str(v)))
        unique  = len(set(str(v).strip().lower() for v in row))
        score   = (strings / total) * 0.5 + (unique / total) * 0.3
        if score > best_score:
            best_score = score
            best_row   = i
    return best_row


# ═══════════════════════════════════════════════════════════
# LOADER CONFIG
# ═══════════════════════════════════════════════════════════

JUNK_SHEETS = [
    "summary", "note", "notes", "cover", "instruction",
    "readme", "template", "info", "help", "blank",
    "sheet1", "sheet2", "sheet3", "dashboard", "index"
]


# ═══════════════════════════════════════════════════════════
# EXCEL MULTI-SHEET LOADER
# Sheet name ko _sheet_name column mein save karta hai
# Taaki baad mein wapas alag sheets mein save kar sakein
# ═══════════════════════════════════════════════════════════

def _load_excel_multisheet(file_path: Path) -> dict:
    """
    Excel file ki saari valid sheets load karo.
    Return: { sheet_name: DataFrame } — har sheet bilkul alag, kabhi merge nahi.
    """
    try:
        xl     = pd.ExcelFile(file_path)
        sheets = xl.sheet_names
    except Exception as e:
        err(f"{file_path.name} open nahi hua: {e}")
        return {}

    info(f"{file_path.name} — {len(sheets)} sheet(s): {sheets}")

    result = {}
    for sheet in sheets:
        sheet_l = sheet.strip().lower()

        # Junk skip
        if any(j == sheet_l for j in JUNK_SHEETS):
            warn(f"  Sheet '{sheet}' skip — junk")
            continue

        try:
            df_raw  = pd.read_excel(file_path, sheet_name=sheet,
                                    header=None, dtype=str, nrows=20)
            hdr_row = _detect_header(df_raw)
            df      = pd.read_excel(file_path, sheet_name=sheet,
                                    header=hdr_row, dtype=str)
        except Exception as e:
            warn(f"  Sheet '{sheet}' load failed: {e}")
            continue

        df = df.dropna(how="all").dropna(axis=1, how="all")
        df.columns = [str(c).strip() for c in df.columns]

        if df.empty:
            warn(f"  Sheet '{sheet}' — empty, skip")
            continue

        ok(f"  Sheet '{sheet}' — {len(df)} rows")
        result[sheet] = df  # ✅ Alag alag store, koi concat nahi

    if not result:
        warn(f"{file_path.name} — koi valid sheet nahi mili")

    return result


# ═══════════════════════════════════════════════════════════
# MAIN LOADER
# Priority: clean XLSX → clean CSV → input XLSX → input CSV
# ═══════════════════════════════════════════════════════════

def load_input_file(file_type: str) -> dict:
    """
    Kisi bhi file type ke liye data load karo.

    Priority:
      1. output/clean/clean_{type}.xlsx
      2. output/clean/clean_{type}.csv
      3. input/{type}.xlsx
      4. input/{type}.csv

    Return: { sheet_name: DataFrame }
    CSV ke case mein: { "default": DataFrame }
    Sheets kabhi merge nahi hongi.
    """

    # Priority 1: Clean XLSX
    clean_xlsx = CLEAN_DIR / f"clean_{file_type}.xlsx"
    if clean_xlsx.exists():
        result = _load_excel_multisheet(clean_xlsx)
        if result:
            return result

    # Priority 2: Clean CSV
    clean_csv = CLEAN_DIR / f"clean_{file_type}.csv"
    if clean_csv.exists():
        df = pd.read_csv(clean_csv, dtype=str).dropna(how="all")
        ok(f"clean_{file_type}.csv loaded — {len(df)} rows")
        return {"default": df}

    # Priority 3: Raw input XLSX
    input_xlsx = INPUT_DIR / f"{file_type}.xlsx"
    if input_xlsx.exists():
        result = _load_excel_multisheet(input_xlsx)
        if result:
            return result

    # Priority 4: Raw input CSV
    input_csv = INPUT_DIR / f"{file_type}.csv"
    if input_csv.exists():
        df = pd.read_csv(input_csv, dtype=str).dropna(how="all")
        ok(f"{file_type}.csv loaded — {len(df)} rows")
        return {"default": df}

    warn(f"{file_type} — koi file nahi mili")
    return {}


# ═══════════════════════════════════════════════════════════
# MASTER FILE SAVER
# _sheet_name column hai → XLSX (original sheet names preserve)
# Nahi hai → CSV
# ═══════════════════════════════════════════════════════════

def save_master(data, name: str):
    """
    Master file save karo.

    Logic:
      - dict aaya (multiple/single sheets) → XLSX, har sheet bilkul alag
      - DataFrame aaya (aggregated data)   → CSV
    """

    # ── Dict → XLSX (sheets guaranteed alag) ──
    if isinstance(data, dict):
        if not data:
            warn(f"master_{name} — empty, skip")
            return

        path = MASTER_DIR / f"master_{name}.xlsx"
        total_rows = 0

        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            for sheet_name, sheet_df in data.items():
                if sheet_df.empty:
                    warn(f"  Sheet '{sheet_name}' empty — skip")
                    continue
                sheet_df.to_excel(
                    writer,
                    sheet_name=str(sheet_name)[:31],  # Excel limit
                    index=False
                )
                total_rows += len(sheet_df)
                ok(f"  Sheet '{sheet_name}' — {len(sheet_df)} rows saved")

        ok(f"master_{name}.xlsx saved — {len(data)} sheets, {total_rows} rows")

    # ── DataFrame → CSV (aggregated data) ──
    elif isinstance(data, pd.DataFrame):
        if data.empty:
            warn(f"master_{name} — empty, skip")
            return

        path = MASTER_DIR / f"master_{name}.csv"
        data.to_csv(path, index=False)
        ok(f"master_{name}.csv saved — {len(data)} rows")

# ═══════════════════════════════════════════════════════════
# 1. MASTER REVENUE
# ═══════════════════════════════════════════════════════════

def build_master_revenue() -> pd.DataFrame:
    header("BUILDING master_revenue")

    rev_sheets  = load_input_file("revenue")
    cust_sheets = load_input_file("customers")

    if not rev_sheets:
        err("Revenue file empty — skip")
        return pd.DataFrame()

    # Revenue single sheet expected — pehli valid sheet lo
    rev_proc = next(iter(rev_sheets.values())).copy()

    # Date column dhundo
    date_col = next(
        (c for c in rev_proc.columns
         if c.strip().lower() in ["month", "date", "period", "invoice_date"]),
        None
    )
    if not date_col:
        err("Revenue mein date/month column nahi mila")
        info(f"Columns: {list(rev_proc.columns)}")
        return pd.DataFrame()

    rev_proc["_month"] = rev_proc[date_col].apply(to_month)

    # Amount column dhundo
    amt_col = next(
        (c for c in rev_proc.columns
         if c.strip().lower() in [
             "total_revenue", "total revenue", "amount", "total",
             "net_mrr", "net mrr", "revenue", "total rever"
         ]),
        None
    )
    if not amt_col:
        err("Revenue mein amount column nahi mila")
        info(f"Columns: {list(rev_proc.columns)}")
        return pd.DataFrame()

    rev_proc["_amount"] = rev_proc[amt_col].apply(clean_num)

    # GST column
    gst_col = next(
        (c for c in rev_proc.columns if "gst" in c.strip().lower()), None
    )
    rev_proc["_gst"] = rev_proc[gst_col].apply(clean_num) if gst_col else 0.0

    # Status column dhundo
    status_col = next(
        (c for c in rev_proc.columns if c.strip().lower() == "status"), None
    )
    if status_col:
        rev_proc["_status"] = rev_proc[status_col].str.strip().str.lower().fillna("")
    else:
        rev_proc["_status"] = "paid"  # status col nahi hai toh sab paid maan lo

    # Valid rows — date honi chahiye
    rev_valid = rev_proc[rev_proc["_month"].notna()].copy()
    skipped   = len(rev_proc) - len(rev_valid)
    if skipped > 0:
        warn(f"{skipped} rows skip — blank/invalid date")

    if rev_valid.empty:
        err("Revenue — koi valid date wali row nahi")
        return pd.DataFrame()

    # ── Status-wise filter ────────────────────────────────
    rev_paid     = rev_valid[rev_valid["_status"] == "paid"]
    rev_partial  = rev_valid[rev_valid["_status"] == "partially paid"]
    rev_not_paid = rev_valid[rev_valid["_status"] == "pending"]
    # cancelled aur blank — exclude, count nahi hoga

    ok(f"Paid          : {len(rev_paid):>3} rows  → ₹{rev_paid['_amount'].sum():>12,.0f}")
    ok(f"Partially Paid: {len(rev_partial):>3} rows  → ₹{rev_partial['_amount'].sum():>12,.0f}")
    ok(f"Pending       : {len(rev_not_paid):>3} rows  → ₹{rev_not_paid['_amount'].sum():>12,.0f}")
    warn(f"Excluded      : {len(rev_valid) - len(rev_paid) - len(rev_partial) - len(rev_not_paid):>3} rows  (cancelled/blank)")

    # ── Monthly aggregate — teen alag columns ─────────────
    def monthly_sum(df, col_name):
        if df.empty:
            return pd.DataFrame(columns=["month", col_name])
        return (
            df.groupby("_month")["_amount"]
            .sum()
            .reset_index()
            .rename(columns={"_month": "month", "_amount": col_name})
        )

    paid_monthly     = monthly_sum(rev_paid,     "paid_revenue")
    partial_monthly  = monthly_sum(rev_partial,  "partial_revenue")
    not_paid_monthly = monthly_sum(rev_not_paid, "not_paid_revenue")

    # Base: paid se shuru karo
    monthly_rev = paid_monthly.copy()

    # Partial aur not_paid merge karo
    monthly_rev = monthly_rev.merge(partial_monthly,  on="month", how="outer")
    monthly_rev = monthly_rev.merge(not_paid_monthly, on="month", how="outer")

    # Fillna
    for col in ["paid_revenue", "partial_revenue", "not_paid_revenue"]:
        monthly_rev[col] = monthly_rev[col].fillna(0)

    # total_revenue = sirf paid (standard cash basis)
    monthly_rev["total_revenue"] = monthly_rev["paid_revenue"]

    # GST — sirf paid pe
    gst_monthly = (
        rev_paid.groupby("_month")["_gst"]
        .sum()
        .reset_index()
        .rename(columns={"_month": "month", "_gst": "gst_collected"})
    ) if not rev_paid.empty else pd.DataFrame(columns=["month", "gst_collected"])
    monthly_rev = monthly_rev.merge(gst_monthly, on="month", how="left")
    monthly_rev["gst_collected"] = monthly_rev["gst_collected"].fillna(0)

    # Total deals — sirf paid
    deals_monthly = (
        rev_paid.groupby("_month")["_amount"]
        .count()
        .reset_index()
        .rename(columns={"_month": "month", "_amount": "total_deals"})
    ) if not rev_paid.empty else pd.DataFrame(columns=["month", "total_deals"])
    monthly_rev = monthly_rev.merge(deals_monthly, on="month", how="left")
    monthly_rev["total_deals"] = monthly_rev["total_deals"].fillna(0)

    monthly_rev = monthly_rev.sort_values("month").reset_index(drop=True)
    ok(f"Revenue aggregated — {len(monthly_rev)} months")

    # ── MRR from customers ────────────────────────────────
    cust_proc = next(iter(cust_sheets.values())).copy() if cust_sheets else pd.DataFrame()

    if not cust_proc.empty:
        mrr_col    = next((c for c in cust_proc.columns
                          if c.strip().lower() == "mrr"), None)
        signup_col = next((c for c in cust_proc.columns
                          if c.strip().lower() == "signup_date"), None)
        churn_col  = next((c for c in cust_proc.columns
                          if c.strip().lower() == "churn_date"), None)

        if mrr_col and signup_col:
            cust_proc["_mrr"]          = cust_proc[mrr_col].apply(clean_num)
            cust_proc["_signup_month"] = cust_proc[signup_col].apply(to_month)
            cust_proc["_churn_month"]  = cust_proc[churn_col].apply(to_month) \
                                         if churn_col else None

            new_mrr = (
                cust_proc[cust_proc["_signup_month"].notna()]
                .groupby("_signup_month")
                .agg(new_mrr=("_mrr", "sum"), new_customers=("_mrr", "count"))
                .reset_index()
                .rename(columns={"_signup_month": "month"})
            )

            if churn_col and cust_proc["_churn_month"].notna().any():
                churned_mrr = (
                    cust_proc[cust_proc["_churn_month"].notna()]
                    .groupby("_churn_month")
                    .agg(churned_mrr=("_mrr", "sum"),
                         churned_customers=("_mrr", "count"))
                    .reset_index()
                    .rename(columns={"_churn_month": "month"})
                )
            else:
                churned_mrr = pd.DataFrame(
                    columns=["month", "churned_mrr", "churned_customers"])

            monthly_rev = monthly_rev.merge(new_mrr,     on="month", how="left")
            monthly_rev = monthly_rev.merge(churned_mrr, on="month", how="left")

            for col in ["new_mrr", "new_customers", "churned_mrr", "churned_customers"]:
                monthly_rev[col] = monthly_rev[col].fillna(0)

            monthly_rev = monthly_rev.sort_values("month").reset_index(drop=True)

            beg_list, net_list = [], []
            beg = 0.0
            for _, row in monthly_rev.iterrows():
                beg_list.append(beg)
                end = beg + row["new_mrr"] - row["churned_mrr"]
                net_list.append(end)
                beg = end

            monthly_rev["beg_mrr"] = beg_list
            monthly_rev["net_mrr"] = net_list
            monthly_rev["arr"]     = monthly_rev["net_mrr"] * 12
            ok("MRR metrics calculated")
        else:
            warn("mrr/signup_date column nahi — MRR skip")
    else:
        warn("Customer file nahi mili — MRR skip")

    monthly_rev = monthly_rev.sort_values("month").reset_index(drop=True)

    # ── Print ─────────────────────────────────────────────
    print(f"\n  {'Month':<12} {'Paid Rev':>12} {'Partial':>12} {'Pending':>12} {'New MRR':>12} {'Net MRR':>12}")
    print(f"  {'─'*65}")
    for _, row in monthly_rev.iterrows():
        print(f"  {str(row['month']):<12} "
              f"₹{row.get('paid_revenue',    0):>10,.0f} "
              f"₹{row.get('partial_revenue', 0):>10,.0f} "
              f"₹{row.get('not_paid_revenue',0):>10,.0f} "
              f"₹{row.get('new_mrr',         0):>10,.0f} "
              f"₹{row.get('net_mrr',         0):>10,.0f}")
    print(f"  {'─'*65}")
    print(f"  {'TOTAL':<12} "
          f"₹{monthly_rev['paid_revenue'].sum():>10,.0f} "
          f"₹{monthly_rev['partial_revenue'].sum():>10,.0f} "
          f"₹{monthly_rev['not_paid_revenue'].sum():>10,.0f}")

    return monthly_rev

# ═══════════════════════════════════════════════════════════
# 2. MASTER CUSTOMERS
# ═══════════════════════════════════════════════════════════

def build_master_customers() -> pd.DataFrame:
    header("BUILDING master_customers")

    cust_sheets = load_input_file("customers")
    if not cust_sheets:
        err("Customer file empty")
        return pd.DataFrame()

    cust = next(iter(cust_sheets.values())).copy()

    mrr_col    = next((c for c in cust.columns
                      if c.strip().lower() == "mrr"), None)
    signup_col = next((c for c in cust.columns
                      if c.strip().lower() == "signup_date"), None)
    churn_col  = next((c for c in cust.columns
                      if c.strip().lower() == "churn_date"), None)

    if not mrr_col:
        err(f"mrr column nahi mila — columns: {list(cust.columns)}")
        return pd.DataFrame()
    if not signup_col:
        err(f"signup_date column nahi mila — columns: {list(cust.columns)}")
        return pd.DataFrame()

    cust["_mrr"]          = cust[mrr_col].apply(clean_num)
    cust["_signup_month"] = cust[signup_col].apply(to_month)
    cust["_churn_month"]  = cust[churn_col].apply(to_month) if churn_col else None

    signup_months = cust["_signup_month"].dropna().tolist()
    churn_months  = cust["_churn_month"].dropna().tolist() if churn_col else []
    all_months    = sorted(set(signup_months + churn_months))

    if not all_months:
        err("Koi valid month nahi mila")
        return pd.DataFrame()

    rows = []
    beg_mrr = beg_customers = 0.0

    for month in all_months:
        new_df       = cust[cust["_signup_month"] == month]
        new_cust     = len(new_df)
        new_mrr      = new_df["_mrr"].sum()

        churn_df     = cust[cust["_churn_month"] == month] \
                       if churn_col else pd.DataFrame()
        churned_cust = len(churn_df)
        churned_mrr  = churn_df["_mrr"].sum() if not churn_df.empty else 0.0

        end_mrr       = beg_mrr + new_mrr - churned_mrr
        end_customers = beg_customers + new_cust - churned_cust

        rows.append({
            "month":             month,
            "beg_customers":     int(beg_customers),
            "new_customers":     new_cust,
            "churned_customers": churned_cust,
            "end_customers":     int(end_customers),
            "beg_mrr":           round(beg_mrr, 0),
            "new_mrr":           round(new_mrr, 0),
            "churned_mrr":       round(churned_mrr, 0),
            "net_mrr":           round(end_mrr, 0),
            "arr":               round(end_mrr * 12, 0),
            "churn_rate_pct": round((churned_cust / (beg_customers + new_cust) * 100)
            if beg_customers > 0 else 0.0, 2

            ),
        })

        beg_mrr       = end_mrr
        beg_customers = end_customers

    df_monthly = pd.DataFrame(rows)
    ok(f"Customers monthly summary — {len(df_monthly)} months")

    print(f"\n  {'Month':<12} {'Beg':>6} {'New':>6} "
          f"{'Churn':>6} {'End':>6} {'Net MRR':>12}")
    print(f"  {'─'*55}")
    for _, row in df_monthly.iterrows():
        print(f"  {str(row['month']):<12} "
              f"{int(row['beg_customers']):>6} "
              f"{int(row['new_customers']):>6} "
              f"{int(row['churned_customers']):>6} "
              f"{int(row['end_customers']):>6} "
              f"₹{row['net_mrr']:>10,.0f}")

    return df_monthly


# ═══════════════════════════════════════════════════════════
# 3. MASTER EXPENSES
# ═══════════════════════════════════════════════════════════

def build_master_expenses() -> dict:
    header("BUILDING master_expenses")

    sheets = load_input_file("expenses")
    if not sheets:
        err("Expenses file empty")
        return {}

    result = {}
    for sheet_name, exp_proc in sheets.items():
        exp_proc = exp_proc.copy()

        month_col = next(
            (c for c in exp_proc.columns
             if c.strip().lower() in ["month", "period", "date"]), None
        )
        if month_col:
            exp_proc[month_col] = exp_proc[month_col].apply(to_month)
            exp_proc = exp_proc.rename(columns={month_col: "month"})
            before   = len(exp_proc)
            exp_proc = exp_proc[exp_proc["month"].notna()].reset_index(drop=True)
            dropped  = before - len(exp_proc)
            if dropped > 0:
                warn(f"Sheet '{sheet_name}': {dropped} rows drop — blank/invalid month")
            ok(f"Sheet '{sheet_name}': month standardized — {len(exp_proc)} rows")
        else:
            warn(f"Sheet '{sheet_name}': month column nahi mila")

        result[sheet_name] = exp_proc

    ok(f"Expenses — {len(result)} sheets processed")
    return result


# ═══════════════════════════════════════════════════════════
# 4. MASTER CASH FLOW
# ═══════════════════════════════════════════════════════════

def build_master_cash_flow() -> dict:
    header("BUILDING master_cash_flow")

    sheets = load_input_file("cash_flow")
    if not sheets:
        err("Cash flow file empty")
        return {}

    result = {}
    for sheet_name, cf_proc in sheets.items():
        cf_proc   = cf_proc.copy()
        month_col = next(
            (c for c in cf_proc.columns
             if c.strip().lower() in ["month", "period", "date"]), None
        )
        if month_col:
            cf_proc[month_col] = cf_proc[month_col].apply(to_month)
            cf_proc = cf_proc.rename(columns={month_col: "month"})
            cf_proc = cf_proc[cf_proc["month"].notna()]\
                        .sort_values("month").reset_index(drop=True)
            ok(f"Sheet '{sheet_name}': month standardized + sorted — {len(cf_proc)} rows")

        result[sheet_name] = cf_proc

    ok(f"Cash Flow — {len(result)} sheets processed")
    return result


# ═══════════════════════════════════════════════════════════
# 5. MASTER BALANCE SHEET
# ═══════════════════════════════════════════════════════════

def build_master_balance_sheet() -> dict:
    header("BUILDING master_balance_sheet")

    sheets = load_input_file("balance_sheet")
    if not sheets:
        err("Balance sheet file empty")
        return {}

    total = sum(len(df) for df in sheets.values())
    ok(f"Balance Sheet — {len(sheets)} sheets, {total} rows")
    return sheets


# ═══════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════

def convert_all():
    print(f"\n{'='*55}")
    print(f"  CONVERT — Clean → Master")
    print(f"  {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    print(f"{'='*55}")

    results = {}

    df_rev = build_master_revenue()
    save_master(df_rev, "revenue")
    results["revenue"] = df_rev

    df_cust = build_master_customers()
    save_master(df_cust, "customers")
    results["customers"] = df_cust

    df_exp = build_master_expenses()
    save_master(df_exp, "expenses")
    results["expenses"] = df_exp

    df_cf = build_master_cash_flow()
    save_master(df_cf, "cash_flow")
    results["cash_flow"] = df_cf

    df_bs = build_master_balance_sheet()
    save_master(df_bs, "balance_sheet")
    results["balance_sheet"] = df_bs

    # Summary
    header("SUMMARY")
    for name, data in results.items():
        if isinstance(data, dict):
            empty  = not data
            rows   = sum(len(df) for df in data.values())
            sheets = len(data)
        else:
            empty  = data.empty
            rows   = len(data) if not empty else 0
            sheets = 1

        status = "❌" if empty else "✅"
        xlsx   = (MASTER_DIR / f"master_{name}.xlsx").exists()
        fmt    = "XLSX" if xlsx else "CSV"
        print(f"  {status}  master_{name:<20} {rows:>5} rows  {sheets} sheet(s)  [{fmt}]")

    print(f"\n  ➡️  Ab kpi.py chalao\n")
    return results


if __name__ == "__main__":
    convert_all()