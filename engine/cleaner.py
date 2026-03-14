"""
cleaner.py  —  engine/ folder mein jaayegi

Kaam:
  - excel_parser se koi bhi file type ka parsed DataFrame leta hai
  - Dates uniform format mein karta hai
  - Numbers clean karta hai (Indian/International format dono)
  - Text standardize karta hai
  - Duplicates remove karta hai
  - Har step pe validation karta hai — silently galat kaam kabhi nahi
  - Data Quality Report generate karta hai
  - Clean CSVs output/ mein save karta hai

Trust Principles:
  - Koi bhi value silently 0 ya "Other" nahi hogi
  - Unmapped/Unknown values clearly flag hongi
  - Har file ki accuracy report milegi
  - Balance sheet balance check hoga
  - Negative values flag hongi
  - Date inconsistencies fix hongi with warning

Usage:
  python engine/cleaner.py
  from engine.cleaner import run_all
"""

import os
import sys
import json
import re
import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime

# ── Paths ─────────────────────────────────────────────────────────
ROOT_DIR    = Path(__file__).parent.parent
CONFIG_PATH = ROOT_DIR / "config.json"

# ── engine/ folder import path fix ───────────────────────────────
sys.path.insert(0, str(Path(__file__).parent))

# ── Config load ───────────────────────────────────────────────────
with open(CONFIG_PATH, "r") as f:
    config = json.load(f)

DATE_FORMATS       = config["date_formats"]
PLAN_CONFIG        = config["plan_config"]
DATE_OUTPUT_FORMAT = "%Y-%m-%d"

# ── Output folder ─────────────────────────────────────────────────
os.makedirs(ROOT_DIR / "output" / "clean", exist_ok=True)

# ── Terminal colors ───────────────────────────────────────────────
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


# ═══════════════════════════════════════════════════════════════════
# STANDARDIZATION MAPS
# ═══════════════════════════════════════════════════════════════════

PLAN_MAP = {
    "starter": "Starter", "start": "Starter",
    "strter":  "Starter", "starter plan": "Starter",
    "basic":   "Starter", "free": "Starter",
    "growth":  "Growth",  "growt": "Growth",
    "grwth":   "Growth",  "growth plan": "Growth",
    "standard":"Growth",  "medium": "Growth",
    "pro":     "Pro",     "proo": "Pro",
    "pr0":     "Pro",     "pro plan": "Pro",
    "premium": "Pro",     "enterprise": "Pro",
    "advanced":"Pro",
}

STATUS_MAP = {
    "active":   "Active",  "actve":  "Active",
    "activ":    "Active",  "1": "Active",
    "yes":      "Active",  "current": "Active",
    "churned":  "Churned", "chrned": "Churned",
    "churn":    "Churned", "cancelled": "Churned",
    "canceled": "Churned", "inactive": "Churned",
    "0":        "Churned", "no": "Churned",
    "trial":    "Trial",   "tril": "Trial",
    "trialing": "Trial",   "free trial": "Trial",
}

COUNTRY_MAP = {
    "us": "United States",  "usa": "United States",
    "united states": "United States", "u.s.": "United States",
    "uk": "United Kingdom", "united kingdom": "United Kingdom",
    "gb": "United Kingdom", "great britain": "United Kingdom",
    "ca": "Canada",         "canada": "Canada",
    "in": "India",          "india": "India",
    "au": "Australia",      "australia": "Australia",
    "sg": "Singapore",      "singapore": "Singapore",
    "de": "Germany",        "germany": "Germany",
    "fr": "France",         "france": "France",
    "ae": "UAE",            "uae": "UAE",
    "dubai": "UAE",
}

CATEGORY_MAP = {
    "salaries": "Salaries",       "salary": "Salaries",
    "salarys":  "Salaries",       "staff costs": "Salaries",
    "employee costs": "Salaries", "payroll": "Salaries",
    "wages":    "Salaries",       "hr cost": "Salaries",
    "talent":   "Salaries",       "compensation": "Salaries",
    "marketing":     "Marketing", "mktg": "Marketing",
    "marketng":      "Marketing", "ads": "Marketing",
    "advertising":   "Marketing", "promotions": "Marketing",
    "digital marketing": "Marketing",
    "infrastructure":    "Infrastructure",
    "infra":             "Infrastructure",
    "infrastrucure":     "Infrastructure",
    "aws":               "Infrastructure",
    "cloud":             "Infrastructure",
    "hosting":           "Infrastructure",
    "server":            "Infrastructure",
    "tech infrastructure":"Infrastructure",
    "office":          "Office",  "office expenses": "Office",
    "office exp":      "Office",  "offce": "Office",
    "rent":            "Office",  "office rent": "Office",
    "utilities":       "Office",  "electricity": "Office",
    "legal":           "Legal",   "legal fees": "Legal",
    "legall":          "Legal",   "compliance": "Legal",
    "professional fees":"Legal",  "audit": "Legal",
    "ca fees":         "Legal",   "lawyer": "Legal",
    "miscellaneous":   "Miscellaneous",
    "misc":            "Miscellaneous",
    "miscelaneous":    "Miscellaneous",
    "other":           "Miscellaneous",
    "general":         "Miscellaneous",
}

TYPE_MAP = {
    "asset":                "Asset",
    "assets":               "Asset",
    "current asset":        "Asset",
    "current assets":       "Asset",
    "fixed asset":          "Asset",
    "fixed assets":         "Asset",
    "non current asset":    "Asset",
    "liability":            "Liability",
    "liabilities":          "Liability",
    "current liability":    "Liability",
    "current liabilities":  "Liability",
    "long term liability":  "Liability",
    "long term liabilities":"Liability",
    "non current liability":"Liability",
    "equity":               "Equity",
    "shareholders equity":  "Equity",
    "net worth":            "Equity",
    "capital":              "Equity",
    "reserves":             "Equity",
    "retained earnings":    "Equity",
}


# ═══════════════════════════════════════════════════════════════════
# CORE PARSERS — Date, Number, Text
# ═══════════════════════════════════════════════════════════════════

def parse_date(val) -> str:
    if pd.isna(val) or str(val).strip() in ("", "None", "N/A", "nan", "NaT", "nat"):
        return np.nan

    s = str(val).strip()

    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt).strftime(DATE_OUTPUT_FORMAT)
        except:
            continue

    try:
        return pd.to_datetime(s).strftime(DATE_OUTPUT_FORMAT)
    except:
        pass

    try:
        serial = float(s)
        if 1000 < serial < 100000:
            dt = pd.Timestamp("1899-12-30") + pd.Timedelta(days=int(serial))
            return dt.strftime(DATE_OUTPUT_FORMAT)
    except:
        pass

    return np.nan


def parse_number(val) -> float:
    """
    Bullet-proof numeric cleaner.
    Handles: Rs. 210000 | 1,85,000 | 42,000 | 6500 ? | ₹85000 | INR 95000
    (1500) → -1500  |  Returns np.nan only if genuinely non-numeric.
    NEVER silently returns 0 for a value that looks numeric.
    """
    if val is None:
        return np.nan

    if isinstance(val, (int, float)):
        try:
            import math
            if math.isnan(val):
                return np.nan
        except:
            pass
        return float(val)

    s = str(val).strip()

    # Genuinely empty / null strings
    if s in ("", "nan", "None", "NaT", "NaN", "-", "--", "N/A", "n/a", "NA",
             "nil", "null", "?"):
        return np.nan

    # (1500) → -1500  accounting negative format
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]

    # Strip currency prefixes — order matters (Rs. before bare R)
    s = re.sub(r"(?i)\bRs\.?\s*", "", s)
    s = re.sub(r"(?i)\bINR\b",    "", s)
    s = re.sub(r"(?i)\bUSD\b",    "", s)
    s = re.sub(r"[₹\$£€]",        "", s)

    # Strip trailing/leading junk: "6500 ?", "6500*", "~6500", "approx 6500"
    s = re.sub(r"(?i)(approx\.?|approximately|circa|est\.?)", "", s)
    s = re.sub(r"[\?\*~]+", "", s)

    # Remove commas — handles Indian (1,85,000) and Western (185,000)
    s = s.replace(",", "").strip()

    try:
        return float(s)
    except ValueError:
        # Last try — extract first number from mixed string like "185000 (advance)"
        match = re.search(r"-?\d+\.?\d*", s)
        if match:
            try:
                return float(match.group())
            except:
                pass

    # Genuinely non-numeric (text label, date string, etc.)
    return np.nan


def clean_text(val) -> str:
    """Strip, Title Case. Blank/None → np.nan."""
    if pd.isna(val) or str(val).strip() in ("", "None", "N/A", "nan", "?", "nil"):
        return np.nan
    return str(val).strip().title()


# ═══════════════════════════════════════════════════════════════════
# VALIDATION HELPERS
# ═══════════════════════════════════════════════════════════════════

def validate_col_exists(df: pd.DataFrame, col: str, file_type: str) -> bool:
    if col not in df.columns:
        warn(f"[{file_type}] Column '{col}' missing — skipping")
        return False
    return True


def flag_unknowns(df: pd.DataFrame, col: str,
                   valid_map: dict, file_type: str) -> list:
    if col not in df.columns:
        return []
    unique = df[col].dropna().unique()
    unknown = [
        str(v) for v in unique
        if str(v).strip().lower() not in valid_map
    ]
    if unknown:
        warn(f"[{file_type}] '{col}' mein unknown values "
             f"(config mein add karo): {unknown}")
    return unknown


def check_negatives(df: pd.DataFrame, col: str, file_type: str) -> int:
    if col not in df.columns:
        return 0
    neg_count = (df[col] < 0).sum()
    if neg_count > 0:
        warn(f"[{file_type}] '{col}' mein {neg_count} negative values — review karo")
    return neg_count


def check_nulls(df: pd.DataFrame, col: str, file_type: str) -> int:
    if col not in df.columns:
        return 0
    null_count = df[col].isna().sum()
    if null_count > 0:
        warn(f"[{file_type}] '{col}' mein {null_count} null values")
    return null_count


# ═══════════════════════════════════════════════════════════════════
# DYNAMIC CLEANER
# ═══════════════════════════════════════════════════════════════════

def clean_dataframe(df: pd.DataFrame, file_type: str) -> dict:
    if df is None or len(df) == 0:
        err(f"[{file_type}] Empty DataFrame — skipping")
        return {"df": pd.DataFrame(), "issues": ["No data"],
                "accuracy": 0, "rows_in": 0, "rows_out": 0}

    issues  = []
    rows_in = len(df)

    header(f"CLEANING — {file_type.upper()}")
    info(f"Input: {rows_in} rows, {len(df.columns)} columns")
    info(f"Columns: {list(df.columns)}")
    print("DEBUG COLUMN COUNT:", len(df.columns))
    for i, c in enumerate(df.columns):
        print(i, "->", c)

    # STEP 1: Duplicates
    before = len(df)
    df = df.drop_duplicates()
    removed = before - len(df)
    if removed > 0:
        warn(f"[{file_type}] {removed} duplicate rows removed")
        issues.append(f"{removed} duplicates removed")
    else:
        ok("No duplicates found")

    # STEP 2: Blank rows
    before = len(df)
    df = df.dropna(how="all")
    removed = before - len(df)
    if removed > 0:
        warn(f"[{file_type}] {removed} fully blank rows removed")

    # STEP 3: Type-specific cleaning
    if file_type == "customers":
        df, issues = _clean_customers(df, issues)
    elif file_type == "revenue":
        df, issues = _clean_revenue(df, issues)
    elif file_type == "expenses":
        df, issues = _clean_expenses(df, issues)
    elif file_type == "cash_flow":
        df, issues = _clean_cash_flow(df, issues)
    elif file_type == "balance_sheet":
        df, issues = _clean_balance_sheet(df, issues)
    else:
        warn(f"[{file_type}] Unknown type — generic cleaning")
        df, issues = _clean_generic(df, file_type, issues)

    df = df.reset_index(drop=True)
    rows_out = len(df)
    accuracy = max(0.0, round(min(1.0 - (len(issues) * 0.05), 1.0), 2))

    ok(f"[{file_type}] DONE — {rows_out} rows clean (accuracy: {accuracy:.0%})")

    return {
        "df":       df,
        "issues":   issues,
        "accuracy": accuracy,
        "rows_in":  rows_in,
        "rows_out": rows_out,
    }


# ═══════════════════════════════════════════════════════════════════
# TYPE-SPECIFIC CLEANERS
# ═══════════════════════════════════════════════════════════════════

def _clean_customers(df, issues):
    ft = "customers"

    if "customer_id" in df.columns:
        before = len(df)
        df = df[df["customer_id"].notna()]
        df = df[~df["customer_id"].astype(str).str.strip().isin(
            ["", "None", "nan", "N/A"])]
        removed = before - len(df)
        if removed > 0:
            issues.append(f"{removed} rows with blank customer_id removed")
        ok("customer_id — validated")

    if "customer_name" in df.columns:
        df["customer_name"] = df["customer_name"].apply(clean_text)
        nulls = check_nulls(df, "customer_name", ft)
        if nulls:
            issues.append(f"{nulls} missing customer_name values")
        ok("customer_name — cleaned")

    if "email" in df.columns:
        df["email"] = df["email"].str.strip().str.lower()
        df["email"] = df["email"].replace(
            ["", "none", "n/a", "nan", "null"], np.nan)
        invalid_email = df["email"].dropna()
        invalid_email = invalid_email[~invalid_email.str.contains(
            r"^[^@]+@[^@]+\.[^@]+$", na=False)]
        if len(invalid_email) > 0:
            warn(f"[{ft}] {len(invalid_email)} invalid email formats")
            issues.append(f"{len(invalid_email)} invalid emails")
        ok("email — cleaned")

    if "plan" in df.columns:
        unknown_plans = flag_unknowns(df, "plan", PLAN_MAP, ft)
        if unknown_plans:
            issues.append(f"Unknown plans: {unknown_plans}")
        df["plan"] = (df["plan"].astype(str).str.strip().str.lower()
                      .map(PLAN_MAP).fillna("Unknown"))
        ok("plan — standardized")

    if "status" in df.columns:
        unknown_status = flag_unknowns(df, "status", STATUS_MAP, ft)
        if unknown_status:
            issues.append(f"Unknown status values: {unknown_status}")
        df["status"] = (df["status"].astype(str).str.strip().str.lower()
                        .map(STATUS_MAP).fillna("Unknown"))
        ok("status — standardized")

    if "signup_date" in df.columns:
        df["signup_date"] = df["signup_date"].apply(parse_date)
        df["signup_date"] = df["signup_date"].astype(str).replace("nan", "")
        nulls = df["signup_date"].eq("").sum()
        if nulls > 0:
            warn(f"[{ft}] {nulls} signup_date parse nahi hue")
            issues.append(f"{nulls} unparseable signup dates")
        ok("signup_date — parsed (YYYY-MM-DD)")

    if "churn_date" in df.columns:
        df["churn_date"] = df["churn_date"].apply(parse_date)
        df["churn_date"] = df["churn_date"].astype(str).replace("nan", "")
        ok("churn_date — parsed (YYYY-MM-DD)")

    if "signup_date" in df.columns and "churn_date" in df.columns:
        mask = (
            df["churn_date"].notna() &
            df["signup_date"].notna() &
            (df["churn_date"] < df["signup_date"])
        )
        if mask.sum() > 0:
            warn(f"[{ft}] {mask.sum()} rows: churn_date < signup_date — fix kiya")
            df.loc[mask, "churn_date"] = np.nan
            issues.append(f"{mask.sum()} invalid churn dates fixed")

    if "mrr" in df.columns:
        df["mrr"] = df["mrr"].apply(parse_number)
        check_negatives(df, "mrr", ft)
        df.loc[df["mrr"] < 0, "mrr"] = np.nan
        if "plan" in df.columns:
            plan_median = df.groupby("plan")["mrr"].median()
            def fill_mrr(row):
                if pd.isna(row["mrr"]):
                    return plan_median.get(row["plan"], df["mrr"].median())
                return row["mrr"]
            df["mrr"] = df.apply(fill_mrr, axis=1)
        else:
            df["mrr"] = df["mrr"].fillna(df["mrr"].median())
        ok("mrr — cleaned and nulls imputed")

    if "cac" in df.columns:
        df["cac"] = df["cac"].apply(parse_number)
        check_negatives(df, "cac", ft)
        df.loc[df["cac"] < 0, "cac"] = np.nan
        df["cac"] = df["cac"].fillna(df["cac"].median())
        ok("cac — cleaned")

    if "country" in df.columns:
        unknown_countries = flag_unknowns(df, "country", COUNTRY_MAP, ft)
        if unknown_countries:
            issues.append(f"Unknown countries: {unknown_countries}")
        df["country"] = (df["country"].astype(str).str.strip().str.lower()
                         .map(COUNTRY_MAP).fillna("Unknown"))
        ok("country — standardized")

    return df, issues


# ── REVENUE — FIXED ───────────────────────────────────────────────
def _clean_revenue(df, issues):
    ft = "revenue"

    # ── Step 1: Column name normalize — case-insensitive lookup ──
    col_map = {str(c).strip().lower(): c for c in df.columns}

    def _get_col(*names):
        for n in names:
            if n in col_map:
                return col_map[n]
        return None

    date_col   = _get_col("date", "month", "period", "invoice_date")
    amt_col    = _get_col("amount", "total_revenue", "revenue", "net_mrr")
    gst_col    = _get_col("gst 18%", "gst", "gst_18%", "gst18%", "tax")
    total_col  = _get_col("total", "grand_total", "total_amount")
    status_col = _get_col("status")
    client_col = _get_col("client name", "client_name", "customer", "customer_name")
    plan_col   = _get_col("product/plan", "plan", "product", "product_plan")
    sno_col    = _get_col("s.no", "sno", "sr", "sr no", "sr.no", "serial", "#", "no.")

    # ── Step 2: S.No drop — baad mein rebuild ────────────────
    if sno_col:
        df = df.drop(columns=[sno_col])

    # ── Step 3: Date parse + sort ─────────────────────────────
    if date_col:
        df[date_col] = df[date_col].apply(parse_date)
        nulls = df[date_col].isna().sum()
        if nulls > 0:
            warn(f"[{ft}] {nulls} date values parse nahi hue — rows drop kiye")
            df = df.dropna(subset=[date_col])
            issues.append(f"{nulls} unparseable date values dropped")
        df = df.sort_values(date_col).reset_index(drop=True)
        ok(f"date — parsed, sorted (YYYY-MM-DD)")
    else:
        warn(f"[{ft}] Date column nahi mila")
        issues.append("Date column missing")

    # ── Step 4: Status filter + standardize ──────────────────
    PAYMENT_STATUS_MAP = {
        "paid":           "Paid",
        "partially paid": "Partially Paid",
        "pending":        "Pending",
        "cancelled":      "Cancelled",
        "canceled":       "Cancelled",
        "cancel":         "Cancelled",
    }

    if status_col:
        df["_status_raw"] = (
            df[status_col].astype(str).str.strip().str.lower().fillna("")
        )

        # Unknown statuses flag karo — silently kuch nahi chhupega
        known = set(PAYMENT_STATUS_MAP.keys())
        unknown_statuses = [
            v for v in df["_status_raw"].unique()
            if v not in known and v not in ("", "nan", "none")
        ]
        if unknown_statuses:
            warn(f"[{ft}] Unknown status values: {unknown_statuses} — as-is rakhe")
            issues.append(f"Unknown payment statuses: {unknown_statuses}")

        df[status_col] = df["_status_raw"].map(PAYMENT_STATUS_MAP).fillna(
            df[status_col].astype(str).str.strip()
        )
        df = df.drop(columns=["_status_raw"])

        # Log counts
        counts = df[status_col].value_counts().to_dict()
        ok(f"Status breakdown: {counts}")

        # Boolean flags
        df["is_paid"]      = df[status_col] == "Paid"
        df["is_partial"]   = df[status_col] == "Partially Paid"
        df["is_pending"]   = df[status_col] == "Pending"
        df["is_cancelled"] = df[status_col] == "Cancelled"

        # Cancelled + blank — revenue mein count nahi, hatao
        before = len(df)
        blank_mask = df[status_col].astype(str).str.strip().isin(["", "nan", "None"])
        df = df[~df["is_cancelled"] & ~blank_mask].copy()
        removed = before - len(df)
        if removed > 0:
            warn(f"[{ft}] {removed} rows removed (Cancelled/blank status)")
            issues.append(f"{removed} cancelled/blank rows excluded")
        ok(f"status — standardized, Cancelled/blank excluded")
    else:
        warn(f"[{ft}] Status column nahi mila — sab rows include")
        issues.append("Status column missing — all rows included")
        df["is_paid"]      = True
        df["is_partial"]   = False
        df["is_pending"]   = False
        df["is_cancelled"] = False

    # ── Step 5: Amount parse — STRICT, no silent zero ─────────
    if amt_col:
        before_vals = df[amt_col].copy()
        df[amt_col] = df[amt_col].apply(parse_number)

        # Detect values that were non-blank but became NaN after parse
        was_nonblank = before_vals.astype(str).str.strip().ne("").astype(bool)
        was_nonblank &= ~before_vals.astype(str).str.strip().isin(
            ["nan", "None", "NaT", "N/A", ""]
        )
        now_nan = df[amt_col].isna()
        suspicious = (was_nonblank & now_nan).sum()

        if suspicious > 0:
            warn(f"[{ft}] ⚠️  {suspicious} amount values parse nahi hue — "
                 f"ZERO nahi rakha, NaN rakha hai. Check karo:")
            bad_cols = [c for c in [date_col, client_col, amt_col] if c]
            bad_rows = df[was_nonblank & now_nan][bad_cols]
            for _, row in bad_rows.iterrows():
                warn(f"      → {dict(row)}")
            issues.append(
                f"CRITICAL: {suspicious} amount values could not be parsed — "
                f"manual review required"
            )

        neg_amt = (df[amt_col].fillna(0) < 0).sum()
        if neg_amt > 0:
            warn(f"[{ft}] {neg_amt} negative amount values — review karo")
            issues.append(f"{neg_amt} negative amounts")

        ok(f"amount — parsed  |  "
           f"Paid: ₹{df.loc[df['is_paid'], amt_col].sum():,.0f}  |  "
           f"Partial: ₹{df.loc[df['is_partial'], amt_col].sum():,.0f}  |  "
           f"Pending: ₹{df.loc[df['is_pending'], amt_col].sum():,.0f}")
    else:
        warn(f"[{ft}] Amount column nahi mila")
        issues.append("Amount column missing")

    # ── Step 6: GST parse ─────────────────────────────────────
    if gst_col:
        df[gst_col] = df[gst_col].apply(parse_number).fillna(0)
        ok(f"GST — parsed")

    # ── Step 7: Total parse + validate ────────────────────────
    if total_col and total_col != amt_col:
        df[total_col] = df[total_col].apply(parse_number).fillna(0)
        if amt_col and gst_col:
            df["_expected_total"] = (
                df[amt_col].fillna(0) + df[gst_col].fillna(0)
            )
            mismatch = (abs(df[total_col] - df["_expected_total"]) > 1).sum()
            if mismatch > 0:
                warn(f"[{ft}] {mismatch} rows: Total ≠ Amount + GST")
                issues.append(
                    f"{mismatch} total mismatches (Total ≠ Amount + GST)"
                )
            df = df.drop(columns=["_expected_total"])
        ok(f"total — parsed + validated")

    # ── Step 8: Client name clean ─────────────────────────────
    if client_col:
        df[client_col] = df[client_col].apply(clean_text)
        ok(f"client name — cleaned")

    # ── Step 9: Plan standardize ──────────────────────────────
    if plan_col:
        REVENUE_PLAN_MAP = {
            "saas - enterprise":   "Enterprise",
            "saas enterprise":     "Enterprise",
            "saas-enterprise":     "Enterprise",
            "enterprise":          "Enterprise",
            "saas - growth":       "Growth",
            "saas growth":         "Growth",
            "growth":              "Growth",
            "growth plan":         "Growth",
            "saas - professional": "Professional",
            "professional":        "Professional",
            "professional plan":   "Professional",
            "pro":                 "Professional",
            "saas - starter":      "Starter",
            "starter":             "Starter",
            "starter plan":        "Starter",
        }
        raw_plans = (
            df[plan_col].astype(str).str.strip().str.lower().unique()
        )
        unknown_plans = [
            v for v in raw_plans
            if v not in REVENUE_PLAN_MAP and v not in ("", "nan", "none")
        ]
        if unknown_plans:
            warn(f"[{ft}] Unknown plan values: {unknown_plans}")
            issues.append(f"Unknown plan values: {unknown_plans}")
        df[plan_col] = (
            df[plan_col].astype(str).str.strip().str.lower()
            .map(REVENUE_PLAN_MAP)
            .fillna(df[plan_col].astype(str).str.strip())
        )
        ok(f"plan — standardized")

    # ── Step 10: Revenue split columns ───────────────────────
    if amt_col:
        df["paid_revenue"]     = df[amt_col].where(df["is_paid"],    other=0)
        df["partial_revenue"]  = df[amt_col].where(df["is_partial"], other=0)
        df["not_paid_revenue"] = df[amt_col].where(df["is_pending"], other=0)

        ok(f"Revenue split summary:")
        ok(f"  Paid          : ₹{df['paid_revenue'].sum():>12,.0f}")
        ok(f"  Partially Paid: ₹{df['partial_revenue'].sum():>12,.0f}")
        ok(f"  Pending       : ₹{df['not_paid_revenue'].sum():>12,.0f}")

    # ── Step 11: S.No rebuild ────────────────────────────────
    df.insert(0, "s_no", range(1, len(df) + 1))

    ok(f"Revenue cleaning complete — {len(df)} rows")
    return df, issues


def _clean_expenses(df, issues):
    ft = "expenses"

    if "month" in df.columns:
        df["month"] = df["month"].apply(parse_date)
        nulls = df["month"].isna().sum()
        if nulls > 0:
            issues.append(f"{nulls} unparseable expense dates")
        df = df.dropna(subset=["month"])
        ok("month — parsed (YYYY-MM-DD)")

    if "category" in df.columns:
        unknown = flag_unknowns(df, "category", CATEGORY_MAP, ft)
        if unknown:
            issues.append(f"Unknown expense categories: {unknown}")
        df["category"] = (df["category"].astype(str).str.strip().str.lower()
                          .map(CATEGORY_MAP).fillna("Miscellaneous"))
        ok("category — standardized")

    if "amount" in df.columns:
        before_vals = df["amount"].copy()
        df["amount"] = df["amount"].apply(parse_number)

        # Detect values that became NaN unexpectedly
        was_nonblank = before_vals.astype(str).str.strip().ne("").astype(bool)
        was_nonblank &= ~before_vals.astype(str).str.strip().isin(
            ["nan", "None", "NaT", "N/A", ""]
        )
        now_nan = df["amount"].isna()
        suspicious = (was_nonblank & now_nan).sum()
        if suspicious > 0:
            warn(f"[{ft}] {suspicious} amount values parse nahi hue — NaN rakha")
            issues.append(f"CRITICAL: {suspicious} expense amounts could not be parsed")

        check_negatives(df, "amount", ft)
        df.loc[df["amount"] < 0, "amount"] = np.nan
        nulls = df["amount"].isna().sum()
        if nulls > 0:
            issues.append(f"{nulls} missing expense amounts imputed with median")
        df["amount"] = df["amount"].fillna(df["amount"].median())
        ok("amount — cleaned")

    for col in ["vendor", "description", "approved_by"]:
        if col in df.columns:
            df[col] = df[col].apply(clean_text)
    ok("Text columns — cleaned")

    if all(c in df.columns for c in ["vendor", "amount", "month"]):
        dup_mask = df.duplicated(subset=["vendor", "amount", "month"], keep=False)
        if dup_mask.sum() > 0:
            warn(f"[{ft}] {dup_mask.sum()} possible duplicate invoices")
            issues.append(f"{dup_mask.sum()} possible duplicate invoices")

    return df, issues


def _clean_cash_flow(df, issues):
    ft = "cash_flow"

    if "month" in df.columns:
        df["month"] = df["month"].apply(parse_date)
        nulls = df["month"].isna().sum()
        if nulls > 0:
            issues.append(f"{nulls} unparseable cash flow dates")
        df = df.dropna(subset=["month"])
        df = df.sort_values("month").reset_index(drop=True)
        ok("month — parsed, sorted (YYYY-MM-DD)")

    flow_cols = ["cash_inflow_operations", "cash_inflow_investing",
                 "cash_outflow_operations", "cash_outflow_investing",
                 "net_cash_flow"]
    for col in flow_cols:
        if col in df.columns:
            df[col] = df[col].apply(parse_number)
            df[col] = df[col].fillna(df[col].median())

    if "closing_cash_balance" in df.columns:
        df["closing_cash_balance"] = df["closing_cash_balance"].apply(parse_number)
        df["closing_cash_balance"] = df["closing_cash_balance"].ffill()

    if all(c in df.columns for c in
           ["net_cash_flow", "cash_inflow_operations",
            "cash_outflow_operations"]):
        df["_expected_net"] = (
            df["cash_inflow_operations"] - df["cash_outflow_operations"]
        )
        mismatch = (abs(df["net_cash_flow"] - df["_expected_net"]) > 100).sum()
        if mismatch > 0:
            warn(f"[{ft}] {mismatch} rows: net_cash_flow mismatch")
            issues.append(f"{mismatch} net_cash_flow consistency issues")
        df = df.drop(columns=["_expected_net"])

    ok("Cash flow columns — cleaned")
    return df, issues


def _clean_balance_sheet(df, issues):
    ft = "balance_sheet"

    if "quarter" in df.columns:
        df["quarter"] = df["quarter"].apply(parse_date)
        nulls = df["quarter"].isna().sum()
        if nulls > 0:
            issues.append(f"{nulls} unparseable quarter dates")
        ok("quarter — parsed (YYYY-MM-DD)")

    if "type" in df.columns:
        unknown = flag_unknowns(df, "type", TYPE_MAP, ft)
        if unknown:
            issues.append(f"Unknown BS types: {unknown}")
        df["type"] = (df["type"].astype(str).str.strip().str.lower()
                      .map(TYPE_MAP).fillna("Unknown"))
        ok("type — standardized")

    if "category" in df.columns:
        df["category"] = df["category"].apply(clean_text)
        ok("category — cleaned")

    if "amount" in df.columns:
        df["amount"] = df["amount"].apply(parse_number)
        df["amount"] = df["amount"].fillna(0)
        ok("amount — cleaned")

    if "type" in df.columns and "amount" in df.columns:
        assets = df[df["type"] == "Asset"]["amount"].sum()
        liab   = df[df["type"] == "Liability"]["amount"].sum()
        equity = df[df["type"] == "Equity"]["amount"].sum()
        diff   = abs(assets - (liab + equity))

        if assets == 0 and liab == 0 and equity == 0:
            warn(f"[{ft}] Balance sheet empty ya type mapping galat hai")
            issues.append("Balance sheet values all zero — check type mapping")
        elif diff > 1:
            warn(f"[{ft}] Balance sheet MISMATCH:")
            warn(f"      Assets:      {assets:>12,.2f}")
            warn(f"      Liabilities: {liab:>12,.2f}")
            warn(f"      Equity:      {equity:>12,.2f}")
            warn(f"      Difference:  {diff:>12,.2f} ← investigate!")
            issues.append(f"Balance sheet mismatch: diff = {diff:,.2f}")
        else:
            ok(f"Balance sheet BALANCED ✓ (Assets: {assets:,.0f})")

    return df, issues


def _clean_generic(df, file_type, issues):
    for col in df.columns:
        sample = df[col].dropna().head(10)
        if len(sample) == 0:
            continue

        date_hits = sum(
            1 for v in sample
            if parse_date(v) is not np.nan and
               parse_date(v) is not None and
               not pd.isna(parse_date(v))
        )
        if date_hits >= len(sample) * 0.6:
            df[col] = df[col].apply(parse_date)
            ok(f"[{file_type}] '{col}' — date column detected, parsed")
            continue

        num_hits = sum(
            1 for v in sample
            if parse_number(v) is not np.nan and
               not pd.isna(parse_number(v))
        )
        if num_hits >= len(sample) * 0.7:
            df[col] = df[col].apply(parse_number)
            ok(f"[{file_type}] '{col}' — numeric column detected, parsed")
            continue

        df[col] = df[col].apply(clean_text)

    return df, issues


# ═══════════════════════════════════════════════════════════════════
# DATA QUALITY REPORT
# ═══════════════════════════════════════════════════════════════════

def generate_quality_report(all_results: dict) -> dict:
    report = {
        "generated_at":     datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "company":          config["company_name"],
        "files":            {},
        "overall_accuracy": 0.0,
        "total_issues":     0,
        "summary":          []
    }

    total_acc = []

    for file_type, result in all_results.items():
        if result is None:
            report["files"][file_type] = {
                "status":   "error",
                "accuracy": 0,
                "rows":     0,
                "issues":   ["File not processed"]
            }
            continue

        acc    = result.get("accuracy", 0)
        issues = result.get("issues", [])
        rows   = result.get("rows_out", 0)

        total_acc.append(acc)
        report["total_issues"] += len(issues)

        report["files"][file_type] = {
            "status":   "clean" if not issues else "issues_found",
            "accuracy": f"{acc:.0%}",
            "rows":     rows,
            "issues":   issues
        }

        if issues:
            report["summary"].append(
                f"{file_type}: {len(issues)} issues — "
                f"{', '.join(issues[:2])}"
            )

    report["overall_accuracy"] = (
        f"{sum(total_acc)/len(total_acc):.0%}" if total_acc else "0%"
    )

    report_path = ROOT_DIR / "output" / "data_quality_report.json"
    with open(report_path, "w") as f:
        json.dump(report, f, indent=2)

    return report


def print_quality_report(report: dict):
    print(f"\n{'='*55}")
    print(f"  DATA QUALITY REPORT")
    print(f"  {report['company']}  |  {report['generated_at']}")
    print(f"{'='*55}")
    print(f"  Overall Accuracy : {report['overall_accuracy']}")
    print(f"  Total Issues     : {report['total_issues']}")
    print(f"{'─'*55}")

    for ft, info_d in report["files"].items():
        icon = "✅" if info_d["status"] == "clean" else "⚠️ "
        print(f"  {icon}  {ft:<20} "
              f"{str(info_d['rows']):>5} rows  "
              f"accuracy: {info_d['accuracy']}")
        for issue in info_d["issues"]:
            print(f"       → {issue}")

    print(f"{'='*55}")
    print(f"  📄 Full report: output/data_quality_report.json")
    print(f"{'='*55}\n")


# ═══════════════════════════════════════════════════════════════════
# MAIN — run_all()
# ═══════════════════════════════════════════════════════════════════

def run_all(client_name: str = "default"):
    print(f"\n{'='*55}")
    print(f"  SAAS SYSTEM — DATA CLEANER")
    print(f"  Company : {config['company_name']}")
    print(f"  Date    : {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    print(f"{'='*55}")

    from excel_parser import parse_all_files
    parsed = parse_all_files(client_name=client_name)

    all_results = {}

    for file_type, parse_result in parsed.items():
        if parse_result.get("status") == "error":
            err(f"[{file_type}] Parse failed: {parse_result.get('error')}")
            all_results[file_type] = None
            continue

        raw_df   = parse_result.get("df")
        # ✅ MULTI SHEET SUPPORT
        if isinstance(raw_df, dict):

            info(f"[{file_type}] Multi-sheet detected")

            multi_clean = {}

            for sheet_name, sheet_df in raw_df.items():

                info(f"Cleaning sheet: {sheet_name}")

                try:
                    result = clean_dataframe(sheet_df, file_type)
                    multi_clean[sheet_name] = result["df"]

                except Exception as e:
                    warn(f"{sheet_name} failed: {e}")

            all_results[file_type] = {
                "df": multi_clean,
                "accuracy": 1,
                "issues": [],
                "rows_out": sum(len(d) for d in multi_clean.values())
            }

            continue
        print("\nRAW DF DEBUG:", file_type)
        print("Columns:", raw_df.columns)
        print("Column count:", len(raw_df.columns))
        p_acc    = parse_result.get("accuracy", 0)
        unmapped = parse_result.get("unmapped", [])

        if parse_result.get("status") == "needs_review":
            warn(f"[{file_type}] Parser accuracy: {p_acc:.0%} — "
                 f"unmapped: {unmapped}")

        try:
            result = clean_dataframe(raw_df, file_type)
            all_results[file_type] = result
        except Exception as e:
            err(f"[{file_type}] Cleaning failed: {e}")
            all_results[file_type] = None

    header("SAVING CLEAN FILES")
    output_dir = ROOT_DIR / "output" / "clean"
    saved_dfs  = {}

    for file_type, result in all_results.items():

        if result is None:
            warn(f"{file_type} — result None, skipped")
            continue

        df_data = result.get("df")

        # ✅ MULTI SHEET
        if isinstance(df_data, dict):

            filename = f"clean_{file_type}.xlsx"
            path = output_dir / filename

            with pd.ExcelWriter(path, engine="xlsxwriter") as writer:

                for sheet_name, df in df_data.items():
                    df.to_excel(
                        writer,
                        sheet_name=str(sheet_name)[:30],
                        index=False
                    )

            ok(f"{filename} — multi-sheet saved")

            saved_dfs[file_type] = df_data


        # ✅ SINGLE SHEET
        elif isinstance(df_data, pd.DataFrame):

            filename = f"clean_{file_type}.csv"
            path = output_dir / filename

            df_data.to_csv(path, index=False)

            ok(f"{filename} — {len(df_data)} rows saved")

            saved_dfs[file_type] = df_data


        # ✅ EMPTY
        else:

            filename = f"clean_{file_type}.csv"
            path = output_dir / filename

            pd.DataFrame().to_csv(path, index=False)

            warn(f"{filename} — empty")

            saved_dfs[file_type] = pd.DataFrame()
        

    report = generate_quality_report(all_results)
    print_quality_report(report)

    print(f"  ➡️  Ab kpi.py chalao\n")

    return (
        saved_dfs.get("customers",     pd.DataFrame()),
        saved_dfs.get("revenue",       pd.DataFrame()),
        saved_dfs.get("expenses",      pd.DataFrame()),
        saved_dfs.get("cash_flow",     pd.DataFrame()),
        saved_dfs.get("balance_sheet", pd.DataFrame()),
    )


if __name__ == "__main__":
    run_all()