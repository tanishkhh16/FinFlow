"""
excel_parser.py  —  engine/ folder mein jaayegi

Kaam:
  - config.json se saari mappings padhta hai
  - Koi bhi .xlsx / .xls / .csv file load karta hai
  - Header row auto-detect karta hai
  - Columns config ke column_mapping se match karta hai
  - Multiple files ho toh merge karta hai
  - Confident nahi → suggestions return karta hai
  - Mappings save karta hai → agli baar automatic

Usage:
  from engine.excel_parser import parse_file, parse_all_files

  # Single file
  result = parse_file("input/revenue.xlsx", "revenue", client_name="TechNova")

  # Config ki saari files ek saath
  all_data = parse_all_files(client_name="TechNova")
"""

import os
import json
import re
import pandas as pd
import numpy as np
from pathlib import Path
from difflib import get_close_matches

# ── Paths ─────────────────────────────────────────────────────
ROOT_DIR      = Path(__file__).parent.parent
CONFIG_PATH   = ROOT_DIR / "config.json"
MAPPINGS_PATH = ROOT_DIR / "mappings.json"

# ── Config load ───────────────────────────────────────────────
with open(CONFIG_PATH, "r") as f:
    config = json.load(f)

FILES          = config["files"]
COLUMN_MAPPING = config["column_mapping"]

# ── Terminal colors ───────────────────────────────────────────
GREEN  = "\033[92m"
YELLOW = "\033[93m"
RED    = "\033[91m"
RESET  = "\033[0m"

def ok(msg):     print(f"  {GREEN}✅  {msg}{RESET}")
def warn(msg):   print(f"  {YELLOW}⚠️   {msg}{RESET}")
def err(msg):    print(f"  {RED}❌  {msg}{RESET}")
def header(msg): print(f"\n{'='*55}\n  {msg}\n{'='*55}")


# ═════════════════════════════════════════════════════════════
# STEP 1 — FILE LOAD
# ═════════════════════════════════════════════════════════════

def load_file(filepath: str) -> dict:
    """
    Koi bhi .xlsx / .xls / .csv lo — smart load karo.

    Returns:
      { df, sheet_name, header_row, error }
    """
    path = Path(filepath)

    if not path.exists():
        return {"df": None, "error": f"File nahi mili: {filepath}"}

    ext = path.suffix.lower()

    try:
        # ── CSV ───────────────────────────────────────────────
        if ext == ".csv":
            df = pd.read_csv(filepath, dtype=str,
                             encoding="utf-8", on_bad_lines="skip")
            df = _clean_df(df)
            ok(f"CSV loaded — {len(df)} rows, {len(df.columns)} cols")
            return {"df": df, "sheet_name": "CSV",
                    "header_row": 0, "error": None}

        # ── EXCEL ─────────────────────────────────────────────
        xl = pd.ExcelFile(filepath)
        all_sheets = xl.sheet_names
        ok(f"Excel opened — sheets: {all_sheets}")

        # ✅ MULTI SHEET MODE
        if len(all_sheets) > 1:

            ok("Multiple sheets detected — multi-sheet mode ON")

            sheet_data = {}

            for sheet in all_sheets:

                try:
                    ok(f"Reading sheet: {sheet}")

                    df_raw = pd.read_excel(
                        filepath,
                        sheet_name=sheet,
                        header=None,
                        dtype=str,
                        nrows=40
                    )

                    header_row = _detect_header_row(df_raw)

                    df = pd.read_excel(
                        filepath,
                        sheet_name=sheet,
                        header=header_row,
                        dtype=str
                    )

                    df = _clean_df(df)

                    if len(df) == 0:
                        warn(f"{sheet} empty — skipped")
                        continue

                    sheet_data[sheet] = df

                    ok(f"{sheet} → {len(df)} rows loaded")

                except Exception as e:
                    warn(f"{sheet} failed: {e}")

            if not sheet_data:
                return {"df": None, "error": "No valid sheets found"}

            return {
                "df": sheet_data,   # ✅ dict return
                "sheet_name": "MULTI",
                "header_row": None,
                "error": None
            }


        # ✅ SINGLE SHEET MODE (old logic)
        best_sheet = _pick_best_sheet(xl, all_sheets)
        ok(f"Sheet selected: '{best_sheet}'")

        df_raw = pd.read_excel(
            filepath,
            sheet_name=best_sheet,
            header=None,
            dtype=str,
            nrows=40
        )

        header_row = _detect_header_row(df_raw)
        ok(f"Header row: {header_row}")

        df = pd.read_excel(
            filepath,
            sheet_name=best_sheet,
            header=header_row,
            dtype=str
        )

        df = _clean_df(df)

        ok(f"Loaded — {len(df)} rows, {len(df.columns)} cols")

        return {
            "df": df,
            "sheet_name": best_sheet,
            "header_row": header_row,
            "error": None
        }

    except Exception as e:
        err(f"Load failed: {e}")
        return {"df": None, "error": str(e)}


def _pick_best_sheet(xl, sheets: list) -> str:
    """Sabse zyada data wali meaningful sheet choose karo."""
    junk = ["summary", "note", "cover", "instruction",
            "readme", "template", "blank", "info", "help"]
    best, best_count = sheets[0], 0

    for sheet in sheets:
        if any(j in sheet.lower() for j in junk):
            continue
        try:
            df_tmp = pd.read_excel(xl, sheet_name=sheet,
                                    header=None, nrows=100)
            count = df_tmp.notna().sum().sum()
            if count > best_count:
                best_count = count
                best = sheet
        except:
            continue
    return best


def _detect_header_row(df_raw: pd.DataFrame) -> int:
    """
    Row 0-15 mein header dhundo.
    Header = zyada strings, zyada unique values, kam blanks.
    """
    best_row, best_score = 0, -1

    for i in range(min(15, len(df_raw))):
        row = df_raw.iloc[i].dropna()
        if len(row) < 2:
            continue

        total   = len(row)
        strings = sum(1 for v in row
                      if isinstance(v, str) and not _is_number(str(v)))
        unique  = len(set(str(v).strip().lower() for v in row))
        blanks  = df_raw.iloc[i].isna().sum()
        ncols   = max(len(df_raw.columns), 1)

        score = ((strings / total) * 0.5 +
                 (unique  / total) * 0.3 -
                 (blanks  / ncols) * 0.2)

        if score > best_score:
            best_score = score
            best_row   = i

    return best_row


def _is_number(val: str) -> bool:
    try:
        float(str(val).replace(",", "").replace("₹", "").replace("$", ""))
        return True
    except:
        return False


def _clean_df(df: pd.DataFrame) -> pd.DataFrame:
    """Blank rows/cols hatao, column names saaf karo."""
    df = df.dropna(how="all")
    df = df.dropna(axis=1, how="all")
    df.columns = [re.sub(r"\s+", " ", str(c)).strip() for c in df.columns]
    df = df[[c for c in df.columns
             if not str(c).startswith("Unnamed:")]]
    return df.reset_index(drop=True)


# ═════════════════════════════════════════════════════════════
# STEP 2 — COLUMN MATCHING
# Config ke column_mapping se match karo — 3 layers
# ═════════════════════════════════════════════════════════════

def match_column(col_name: str, file_type: str) -> dict:
    with open(CONFIG_PATH, "r") as f:
        cfg = json.load(f)
    mapping = cfg["column_mapping"].get(file_type, {})
    clean = str(col_name).strip().lower()

    # Layer 1 — Exact
    for standard, aliases in mapping.items():
        aliases_lower = [str(a).lower() for a in aliases]
        if clean in aliases_lower:
            return {"match": standard, "method": "exact",
                    "confidence": 1.0}

    # Layer 2 — Partial
    for standard, aliases in mapping.items():
        for alias in aliases:
            a = str(alias).lower()
            if (a in clean and len(a) > 3) or \
               (clean in a and len(clean) > 3):
                return {"match": standard, "method": "partial",
                        "confidence": 0.82}

    # Layer 3 — Fuzzy
    all_aliases = [
        (str(alias).lower(), standard)
        for standard, aliases in mapping.items()
        for alias in aliases
    ]
    matches = get_close_matches(
        clean, [a[0] for a in all_aliases], n=1, cutoff=0.80
    )
    if matches:
        standard = next(s for a, s in all_aliases if a == matches[0])
        return {"match": standard, "method": "fuzzy",
                "confidence": 0.75}

    return {"match": None, "method": "none", "confidence": 0.0}

def map_columns(df: pd.DataFrame, file_type: str) -> dict:
    """
    DataFrame ke har column ko standard name se map karo.

    Returns:
      {
        mapping:    { actual_col: standard_col }
        unmapped:   [ unmatched columns ]
        confidence: float
        details:    { col: {match, method, confidence} }
      }
    """
    mapping, unmapped, details = {}, [], {}

    for col in df.columns:
        result = match_column(col, file_type)

        if result["match"]:
            mapping[col]  = result["match"]
            details[col]  = result
        else:
            unmapped.append(col)
            details[col]  = result

    total      = len(df.columns)
    confidence = len(mapping) / total if total > 0 else 0.0

    if unmapped:
        warn(f"{len(unmapped)} columns match nahi hue:")
        for u in unmapped:
            warn(f"  → '{u}' — config mein add karo")

    return {
        "mapping":    mapping,
        "unmapped":   unmapped,
        "confidence": confidence,
        "details":    details
    }


# ═════════════════════════════════════════════════════════════
# STEP 3 — MAPPING APPLY
# ═════════════════════════════════════════════════════════════

def apply_mapping(df: pd.DataFrame, mapping: dict) -> pd.DataFrame:
    """Mapping apply karo — rename karo, unmapped drop karo."""
    cols = {orig: std for orig, std in mapping.items()
            if orig in df.columns}
    return df[list(cols.keys())].rename(columns=cols).reset_index(drop=True)


# ═════════════════════════════════════════════════════════════
# STEP 4 — MAPPINGS SAVE / LOAD
# ═════════════════════════════════════════════════════════════

def save_mapping(client_name: str, file_type: str,
                 mapping: dict, filename: str = "") -> bool:
    """Client ki mapping mappings.json mein save karo."""
    try:
        data = {}
        if MAPPINGS_PATH.exists():
            with open(MAPPINGS_PATH, "r") as f:
                data = json.load(f)

        if client_name not in data:
            data[client_name] = {}

        data[client_name][file_type] = {
            "column_mapping": mapping,
            "source_file":    filename,
            "last_updated":   pd.Timestamp.now().strftime("%Y-%m-%d %H:%M")
        }

        with open(MAPPINGS_PATH, "w") as f:
            json.dump(data, f, indent=2)

        ok(f"Mapping saved — '{client_name}' / '{file_type}'")
        return True

    except Exception as e:
        err(f"Mapping save failed: {e}")
        return False


def load_saved_mapping(client_name: str, file_type: str):
    """Saved mapping load karo. Returns dict ya None."""
    try:
        if not MAPPINGS_PATH.exists():
            return None
        with open(MAPPINGS_PATH, "r") as f:
            data = json.load(f)
        saved = data.get(client_name, {}).get(file_type)
        if saved:
            ok(f"Saved mapping found — '{client_name}' / '{file_type}'")
            return saved["column_mapping"]
        return None
    except Exception as e:
        warn(f"Mapping load failed: {e}")
        return None


# ═════════════════════════════════════════════════════════════
# MAIN — parse_file()
# Single file parse karo
# ═════════════════════════════════════════════════════════════

def parse_file(filepath: str,
               file_type: str,
               client_name: str     = "default",
               manual_mapping: dict = None) -> dict:
    """
    Single file parse karo.

    Args:
      filepath:       File ka path (.xlsx / .xls / .csv)
      file_type:      "customers" / "revenue" / "expenses" /
                      "cash_flow" / "balance_sheet"
      client_name:    Client naam (mappings yaad rakhne ke liye)
      manual_mapping: User ne UI se manually diya

    Returns:
      {
        status:      "success" / "needs_review" / "error"
        df:          DataFrame (agar success)
        file_type:   str
        accuracy:    float
        unmapped:    list
        suggestions: dict (agar needs_review)
        error:       str  (agar error)
      }
    """
    header(f"PARSING — {Path(filepath).name}  [{file_type}]")

    # ── 1. File load ──────────────────────────────────────────
    load_result = load_file(filepath)
    if load_result["error"]:
        return {"status": "error", "error": load_result["error"],
                "df": None, "file_type": file_type,
                "accuracy": 0, "unmapped": [], "suggestions": {}}

    df = load_result["df"]
    # ✅ MULTI SHEET SUPPORT
    if isinstance(df, dict):

        ok("Multi-sheet data received")

        results = {}

        for sheet_name, sheet_df in df.items():

            ok(f"Processing sheet: {sheet_name}")

            map_result = map_columns(sheet_df, file_type)

            final_mapping = map_result["mapping"]
            confidence    = map_result["confidence"]
            unmapped      = map_result["unmapped"]

            if confidence == 0:
                warn(f"{sheet_name} no match — skipped")
                continue

            df_mapped = apply_mapping(sheet_df, final_mapping)

            results[sheet_name] = df_mapped

            ok(f"{sheet_name} mapped → {len(df_mapped)} rows")

        if not results:
            return {
                "status": "error",
                "df": None,
                "file_type": file_type,
                "accuracy": 0,
                "unmapped": [],
                "suggestions": {},
                "error": "No valid sheets parsed"
            }

        return {
            "status": "success",
            "df": results,   # ✅ dict return
            "file_type": file_type,
            "accuracy": 1,
            "unmapped": [],
            "suggestions": {},
            "error": None
        }

    # ── 2. Mapping decide karo ────────────────────────────────
    if manual_mapping:
        final_mapping = manual_mapping
        confidence    = 1.0
        unmapped      = []
        source        = "manual"

    else:
        # Pehle saved mapping check karo
        saved = load_saved_mapping(client_name, file_type)

        if saved:
            final_mapping = saved
            confidence    = 1.0
            unmapped      = [c for c in df.columns if c not in saved]
            source        = "saved"
        else:
            # Auto map karo
            map_result    = map_columns(df, file_type)
            final_mapping = map_result["mapping"]
            confidence    = map_result["confidence"]
            unmapped      = map_result["unmapped"]
            source        = "auto"

    # ── 3. Summary print ─────────────────────────────────────
    print(f"\n  {'─'*45}")
    print(f"  Mapping Source  : {source}")
    print(f"  Match Rate      : {confidence:.0%}")
    print(f"  Unmapped Cols   : {len(unmapped)}")
    if unmapped:
        for u in unmapped:
            print(f"    → '{u}'")
    print(f"  {'─'*45}")

    # ── 4. Needs review? ─────────────────────────────────────
    if confidence < 0.75 and not manual_mapping and source != "saved":
        warn("Confidence low — UI se mapping confirm karo")
        return {
            "status":      "needs_review",
            "df":          df,
            "file_type":   file_type,
            "accuracy":    confidence,
            "unmapped":    unmapped,
            "suggestions": {col: match_column(col, file_type)
                            for col in df.columns},
            "error":       None
        }

    # ── 5. Mapping apply karo ─────────────────────────────────
    df_mapped = apply_mapping(df, final_mapping)
    ok(f"Columns mapped — {list(df_mapped.columns)}")

    # ── 6. Auto mapping save karo ────────────────────────────
    if source == "auto" and confidence >= 0.75:
        save_mapping(client_name, file_type,
                     final_mapping, Path(filepath).name)

    ok(f"DONE — {len(df_mapped)} rows ready")

    return {
        "status":      "success",
        "df":          df_mapped,
        "file_type":   file_type,
        "accuracy":    confidence,
        "unmapped":    unmapped,
        "suggestions": {},
        "error":       None
    }


def _fix_duplicate_cols(df: pd.DataFrame) -> pd.DataFrame:
    """Duplicate column names fix karo — concat ke liye zaroori."""
    cols = pd.Series(df.columns)
    seen = {}
    new_cols = []
    for col in cols:
        if col in seen:
            seen[col] += 1
            new_cols.append(f"{col}_{seen[col]}")
        else:
            seen[col] = 0
            new_cols.append(col)
    df.columns = new_cols
    return df


# ═════════════════════════════════════════════════════════════
# parse_all_files()
# Config ki saari files ek saath parse karo
# ═════════════════════════════════════════════════════════════

def parse_all_files(client_name: str = "default") -> dict:
    """
    config.json ke FILES mein jo bhi files hain sab parse karo.
    Multiple files ho toh merge karo.

    Returns:
      {
        "customers":     { status, df, accuracy, unmapped }
        "revenue":       { status, df, accuracy, unmapped }
        "expenses":      { status, df, accuracy, unmapped }
        "cash_flow":     { status, df, accuracy, unmapped }
        "balance_sheet": { status, df, accuracy, unmapped }
      }
    """
    header("PARSING ALL FILES")
    results = {}

    for file_type, file_paths in FILES.items():

        # String bhi ho sakta hai, list bhi — dono handle karo
        if isinstance(file_paths, str):
            file_paths = [file_paths]

        dfs      = []
        errors   = []
        accuracy = []
        unmapped = []

        for filepath in file_paths:
            result = parse_file(filepath, file_type, client_name)

            if result["status"] == "success":
                dfs.append(result["df"])
                accuracy.append(result["accuracy"])
                unmapped.extend(result["unmapped"])

            elif result["status"] == "needs_review":
                # Partial data bhi rakh lo — UI fix karega
                dfs.append(result["df"])
                accuracy.append(result["accuracy"])
                unmapped.extend(result["unmapped"])
                errors.append(f"{filepath}: needs review")

            else:
                errors.append(f"{filepath}: {result['error']}")
                warn(f"{file_type} — {filepath} skip kiya: {result['error']}")

        if not dfs:
            # Koi bhi file load nahi hui
            results[file_type] = {
                "status":   "error",
                "df":       None,
                "accuracy": 0.0,
                "unmapped": [],
                "error":    " | ".join(errors)
            }
            continue

        # Multiple files merge karo
        if len(dfs) > 1:
            # Duplicate columns fix karo pehle — concat fail ho jaata hai
            clean_dfs = [_fix_duplicate_cols(df) for df in dfs]
            try:
                df_final = pd.concat(clean_dfs, ignore_index=True)
                ok(f"{file_type} — {len(dfs)} files merged → {len(df_final)} rows")
            except Exception as e:
                warn(f"{file_type} — merge failed ({e}), using first file only")
                df_final = clean_dfs[0]
        else:

            first = dfs[0]

            # ✅ MULTI SHEET CASE
            if isinstance(first, dict):

                ok(f"{file_type} multi-sheet detected")

                df_final = {}

                for sheet_name, sheet_df in first.items():

                    df_final[sheet_name] = _fix_duplicate_cols(sheet_df)

            else:

                df_final = _fix_duplicate_cols(first)

        avg_accuracy = sum(accuracy) / len(accuracy) if accuracy else 0

        results[file_type] = {
            "status":   "needs_review" if errors else "success",
            "df":       df_final,
            "accuracy": avg_accuracy,
            "unmapped": list(set(unmapped)),
            "error":    " | ".join(errors) if errors else None
        }

    # ── Summary ───────────────────────────────────────────────
    print(f"\n{'='*55}")
    print(f"  PARSE SUMMARY")
    print(f"{'='*55}")
    for ft, res in results.items():
        status = "✅" if res["status"] == "success" else \
                 "⚠️ " if res["status"] == "needs_review" else "❌"
        rows   = len(res["df"]) if res["df"] is not None else 0
        print(f"  {status}  {ft:<20} {rows:>5} rows  "
              f"accuracy: {res['accuracy']:.0%}")
    print(f"{'='*55}\n")

    return results


# ═════════════════════════════════════════════════════════════
# TEST — python engine/excel_parser.py <file> <file_type>
# ═════════════════════════════════════════════════════════════

if __name__ == "__main__":
    import sys

    if len(sys.argv) == 3:
        # Single file test
        # python engine/excel_parser.py input/revenue.xlsx revenue
        fpath = sys.argv[1]
        ftype = sys.argv[2]
        result = parse_file(fpath, ftype, client_name="test")

        print(f"\n  Status   : {result['status']}")
        print(f"  Accuracy : {result['accuracy']:.0%}")
        print(f"  Unmapped : {result['unmapped']}")
        if result["df"] is not None:
            print(f"  Columns  : {list(result['df'].columns)}")
            print(f"  Rows     : {len(result['df'])}")
            print(f"\n{result['df'].head(3).to_string()}\n")

    elif len(sys.argv) == 1:
        # Saari files test
        # python engine/excel_parser.py
        all_results = parse_all_files(client_name="test")

    else:
        print("\nUsage:")
        print("  python engine/excel_parser.py input/file.xlsx revenue")
        print("  python engine/excel_parser.py\n")