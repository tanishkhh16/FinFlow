"""
validator.py
CSV files ko check karta hai BEFORE cleaning
Run karo: python validator.py
"""

import json
import os
import pandas as pd

# ── Config load karo ──────────────────────────────────────────
with open("config.json", "r") as f:
    config = json.load(f)

FILES          = config["files"]
COLUMN_MAPPING = config["column_mapping"]

# ── Colors for terminal output ────────────────────────────────
GREEN  = "\033[92m"
RED    = "\033[91m"
YELLOW = "\033[93m"
RESET  = "\033[0m"

def ok(msg):   print(f"  {GREEN}✅  {msg}{RESET}")
def err(msg):  print(f"  {RED}❌  {msg}{RESET}")
def warn(msg): print(f"  {YELLOW}⚠️   {msg}{RESET}")
def header(msg): print(f"\n{'='*55}\n  {msg}\n{'='*55}")


# ── STEP 1: Files exist karti hain? ──────────────────────────
def check_files():
    header("STEP 1 — FILE CHECK")
    all_found = True

    for name, path in FILES.items():
        if os.path.exists(path):
            ok(f"{name}.csv — found")
        else:
            err(f"{name}.csv — NOT FOUND at '{path}'")
            err(f"    → Yeh file input/ folder mein daalo")
            all_found = False

    return all_found


# ── STEP 2: Required columns hain? ───────────────────────────
def check_columns():
    header("STEP 2 — COLUMN CHECK")
    all_ok = True

    for file_key, path in FILES.items():
        if not os.path.exists(path):
            warn(f"{file_key}.csv — skipping (file missing)")
            continue

        print(f"\n  [{file_key.upper()}.CSV]")
        df = pd.read_csv(path, dtype=str, nrows=5)

        # Actual columns jo file mein hain
        actual_cols = [c.strip().lower() for c in df.columns]

        # Required columns jo config mein defined hain
        required_cols = COLUMN_MAPPING.get(file_key, {})

        for standard_name, client_name in required_cols.items():
            client_name_lower = client_name.strip().lower()
            if client_name_lower in actual_cols:
                ok(f"{client_name} — found")
            else:
                err(f"{client_name} — MISSING")
                err(f"    → config.json mein '{file_key}' ke andar"
                    f" '{standard_name}' ka naam check karo")
                err(f"    → File mein available columns: {list(df.columns)}")
                all_ok = False

    return all_ok


# ── STEP 3: Data quality check ────────────────────────────────
def check_data_quality():
    header("STEP 3 — DATA QUALITY CHECK")

    issues_found = []

    for file_key, path in FILES.items():
        if not os.path.exists(path):
            continue

        print(f"\n  [{file_key.upper()}.CSV]")
        df = pd.read_csv(path, dtype=str)
        df.columns = [c.strip().lower() for c in df.columns]

        required_cols = COLUMN_MAPPING.get(file_key, {})

        for standard_name, client_name in required_cols.items():
            client_name_lower = client_name.strip().lower()

            if client_name_lower not in df.columns:
                continue

            col = df[client_name_lower]
            total = len(col)

            # Blank / null check
            blank = col.isin(["", "None", "N/A", "nan", "NaN", "NULL"]) | col.isna()
            blank_count = blank.sum()

            # Duplicate rows check (sirf pehli file ke liye)
            if file_key == "customers":
                dupes = df.duplicated().sum()
                if dupes > 0:
                    warn(f"Duplicate rows found: {dupes} — cleaner remove kar dega")
                    issues_found.append(f"{file_key}: {dupes} duplicate rows")

            if blank_count > 0:
                pct = round(blank_count / total * 100, 1)
                warn(f"{client_name:<30} — {blank_count}/{total} blank ({pct}%)")
                issues_found.append(f"{file_key} → {client_name}: {blank_count} blanks")
            else:
                ok(f"{client_name:<30} — clean")

            # Negative value check (numeric columns ke liye)
            if standard_name in ["mrr", "cac", "amount",
                                  "total_revenue", "closing_cash_balance"]:
                numeric = pd.to_numeric(
                    col.str.replace(r"[^\d.\-]", "", regex=True),
                    errors="coerce"
                )
                neg_count = (numeric < 0).sum()
                if neg_count > 0:
                    warn(f"{client_name:<30} — {neg_count} negative values (data error)")
                    issues_found.append(f"{file_key} → {client_name}: {neg_count} negatives")

    return issues_found


# ── STEP 4: Final Summary ─────────────────────────────────────
def final_summary(files_ok, cols_ok, issues):
    header("FINAL SUMMARY")

    if files_ok and cols_ok and len(issues) == 0:
        ok("Sab kuch theek hai — cleaner.py chala sakte ho!")
        return

    if not files_ok:
        err("Kuch CSV files missing hain — pehle input/ folder mein daalo")

    if not cols_ok:
        err("Kuch columns missing hain — config.json check karo")

    if issues:
        print(f"\n  {YELLOW}Yeh issues cleaner automatically fix kar dega:{RESET}")
        for issue in issues:
            warn(issue)

    print(f"\n  {YELLOW}➡️  In issues ke baad bhi cleaner.py chala sakte ho{RESET}")
    print(f"  {YELLOW}➡️  Sirf missing files aur columns manually fix karne hain{RESET}\n")


# ── MAIN ──────────────────────────────────────────────────────
if __name__ == "__main__":
    print(f"\n{'='*55}")
    print(f"  SAAS SYSTEM — DATA VALIDATOR")
    print(f"  Company: {config['company_name']}")
    print(f"{'='*55}")

    files_ok = check_files()
    cols_ok  = check_columns()
    issues   = check_data_quality()