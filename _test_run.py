"""
================================================================================
EXCEL KEYWORD CATEGORIZER — DATA AUTOMATION TEMPLATE
================================================================================

WHAT THIS SCRIPT DOES
---------------------
1. Reads a large input Excel sheet (.xlsx / .xls / .csv).
2. Scans EVERY CELL of every row for keywords you define below.
3. When a keyword is found, it extracts the SENTENCE containing that keyword.
4. Writes all results to a NEW output Excel file — a single sheet with:

   | Source Row | Source Column | Category | All Matched Keywords | Extracted Sentence(s) | Original Cell Text |

   - "Category"             → category of the FIRST keyword matched.
   - "All Matched Keywords" → every keyword found in that cell (comma-separated),
                              so multi-category cells are never lost.

HOW TO USE (3 STEPS)
--------------------
STEP 1: Fill in the CATEGORIES dictionary below with your keywords.
STEP 2: Set INPUT_FILE and OUTPUT_FILE paths.
STEP 3: Run:  python excel_keyword_categorizer.py

REQUIREMENTS
------------
    pip install pandas openpyxl
    (add  xlrd  if you need old .xls files)
================================================================================
"""

import re
import sys
import pandas as pd

# ==============================================================================
# ▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼  SECTION 1: YOUR KEYWORDS  ▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼
# ==============================================================================
# INSERT YOUR CATEGORIES AND KEYWORDS HERE.
#
# Format:   "Category Name": ["keyword1", "keyword2", ...]
#
# Example (delete this example and add your own):
#     CATEGORIES = {
#         "Billing":   ["invoice", "payment", "refund", "overcharge"],
#         "Technical": ["error", "crash", "bug", "not working"],
#         "Shipping":  ["delivery", "delayed", "tracking"],
#     }
#
# Notes:
#   - Keywords can be single words OR phrases ("not working").
#   - Matching is case-insensitive by default (see Section 2).
#   - A cell can match keywords from several categories; all matches are
#     recorded in the "All Matched Keywords" column.

CATEGORIES = {
    "Billing": ["invoice", "refund", "payment"],
    "Technical": ["error", "crashing", "bug"],
    "Shipping": ["delivery", "delayed", "tracking"],
    # "Your Category 1": ["keyword_a", "keyword_b"],
    # "Your Category 2": ["keyword_c", "keyword_d"],
}

# ==============================================================================
# ▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼  SECTION 2: SETTINGS  ▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼
# ==============================================================================

# --- Path to the Excel file you want to analyze -------------------------------
INPUT_FILE = "test_input.xlsx"                 # ← CHANGE THIS to your file

# --- Sheet to read: name ("Sheet1") or index (0 = first sheet) ---------------
INPUT_SHEET = 0

# --- Path where the categorized results will be saved -------------------------
OUTPUT_FILE = "test_output.xlsx"   # ← CHANGE THIS if you want

# --- Case-insensitive matching? True = "Error" matches "error" ----------------
CASE_INSENSITIVE = True

# --- Whole-word matching? -----------------------------------------------------
# True  → "cat" will NOT match inside "category"  (recommended)
# False → "cat" WILL match inside "category"
WHOLE_WORD = True

# --- Only scan specific columns? ----------------------------------------------
# []                        → scan ALL columns (default)
# ["Comments", "Notes"]     → scan only these columns (must match headers)
COLUMNS_TO_SCAN = []

# --- Skip rows where nothing matched? ------------------------------------------
# True  → output contains matched cells only (recommended)
# False → unmatched cells are also written, with Category = "Uncategorized"
SKIP_NON_MATCHES = True

# ==============================================================================
# ▲▲▲▲▲▲  END OF USER SETTINGS — no changes needed below this line  ▲▲▲▲▲▲▲▲▲▲▲
# ==============================================================================


def load_input(path: str, sheet) -> pd.DataFrame:
    """Read the input file into a DataFrame (all values as text)."""
    if path.lower().endswith(".csv"):
        return pd.read_csv(path, dtype=str)
    return pd.read_excel(path, sheet_name=sheet, dtype=str)


def build_patterns(categories: dict) -> list:
    """
    Pre-compile one regex per keyword.
    Returns a list of tuples: (category, keyword, compiled_regex)
    """
    flags = re.IGNORECASE if CASE_INSENSITIVE else 0
    patterns = []
    for category, keywords in categories.items():
        for kw in keywords:
            esc = re.escape(kw.strip())
            pat = rf"\b{esc}\b" if WHOLE_WORD else esc
            patterns.append((category, kw, re.compile(pat, flags)))
    return patterns


def split_sentences(text: str) -> list:
    """Split cell text into sentences (on . ! ? and line breaks)."""
    parts = re.split(r"(?<=[.!?])\s+|\n+", text)
    return [p.strip() for p in parts if p.strip()]


def analyze_cell(text: str, patterns: list) -> dict | None:
    """
    Scan one cell. Returns a dict with match details, or None if no keyword hit.
    """
    matched_keywords = []   # every keyword found, in order
    categories_hit = []     # every category hit, in order, no duplicates
    sentences_hit = []      # every sentence containing a keyword, no duplicates

    sentences = split_sentences(text)

    for category, keyword, regex in patterns:
        if regex.search(text):
            matched_keywords.append(keyword)
            if category not in categories_hit:
                categories_hit.append(category)
            # Grab each sentence that contains this keyword
            for s in sentences:
                if regex.search(s) and s not in sentences_hit:
                    sentences_hit.append(s)

    if not matched_keywords:
        return None

    return {
        "category": categories_hit[0],                    # first category matched
        "all_categories": ", ".join(categories_hit),      # every category matched
        "all_keywords": ", ".join(matched_keywords),      # every keyword matched
        "sentences": " | ".join(sentences_hit),           # keyword sentences
    }


def main():
    # --- sanity checks --------------------------------------------------------
    if not CATEGORIES:
        sys.exit(
            "\n[!] CATEGORIES is empty.\n"
            "    Open this script and fill in Section 1 with your categories\n"
            "    and keywords before running.\n"
        )

    print(f"[*] Reading: {INPUT_FILE}")
    df = load_input(INPUT_FILE, INPUT_SHEET)
    print(f"[*] Loaded {len(df)} rows x {len(df.columns)} columns")

    # Decide which columns to scan
    cols = COLUMNS_TO_SCAN if COLUMNS_TO_SCAN else list(df.columns)
    missing = [c for c in cols if c not in df.columns]
    if missing:
        sys.exit(f"[!] Columns not found in input file: {missing}\n"
                 f"    Available columns: {list(df.columns)}")

    patterns = build_patterns(CATEGORIES)
    print(f"[*] {len(patterns)} keyword(s) across {len(CATEGORIES)} categories")

    # --- scan every cell ------------------------------------------------------
    results = []
    for row_idx, row in df.iterrows():
        excel_row = row_idx + 2          # +2: header row + 1-based Excel rows
        for col in cols:
            value = row[col]
            if pd.isna(value):
                continue
            text = str(value).strip()
            if not text:
                continue

            hit = analyze_cell(text, patterns)

            if hit:
                results.append({
                    "Source Row": excel_row,
                    "Source Column": col,
                    "Category": hit["category"],
                    "All Matched Categories": hit["all_categories"],
                    "All Matched Keywords": hit["all_keywords"],
                    "Extracted Sentence(s)": hit["sentences"],
                    "Original Cell Text": text,
                })
            elif not SKIP_NON_MATCHES:
                results.append({
                    "Source Row": excel_row,
                    "Source Column": col,
                    "Category": "Uncategorized",
                    "All Matched Categories": "",
                    "All Matched Keywords": "",
                    "Extracted Sentence(s)": "",
                    "Original Cell Text": text,
                })

    # --- write output ---------------------------------------------------------
    out = pd.DataFrame(results, columns=[
        "Source Row", "Source Column", "Category",
        "All Matched Categories", "All Matched Keywords",
        "Extracted Sentence(s)", "Original Cell Text",
    ])

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        out.to_excel(writer, sheet_name="Categorized", index=False)
        # Auto-size columns (capped at 80 chars wide)
        ws = writer.sheets["Categorized"]
        for i, col in enumerate(out.columns, start=1):
            width = max([len(str(col))] + [len(str(v)) for v in out[col].head(200)])
            ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = \
                min(width + 2, 80)

    print(f"[*] {len(out)} categorized entr{'y' if len(out)==1 else 'ies'} written")
    print(f"[✓] Saved: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
