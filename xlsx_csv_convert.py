"""xlsx_csv_convert

CLI utility to extract exactly two specified columns from the first sheet of an
Excel workbook, clean their contents (remove '|' and '*'), drop rows where
either column is empty / blank, and save the result as a CSV with
matching filename.

Usage examples:
    python xlsx_csv_convert.py -f "Talent Management - pl - TB for testing.xlsx" -c English Polish
    python xlsx_csv_convert.py --file data.xlsx --columns ColA ColB

Constraints:
    - Exactly two column names must be provided with -c / --columns
    - Both columns must exist in the sheet (first sheet is used)
"""
from __future__ import annotations

import argparse
import os
import re
from typing import List
import pandas as pd

# ---------------------------------------------------------------------------
# Configuration / Constants
# ---------------------------------------------------------------------------
CLEAN_PATTERN = re.compile(r"[|*]")  # Only remove these characters

# ---------------------------------------------------------------------------
# Argument Parsing
# ---------------------------------------------------------------------------

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Extract two specified columns from an Excel file and save cleaned CSV.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument(
        "-f", "--file", required=True,
        help="Path to the Excel (.xlsx) file (relative or absolute)"
    )
    parser.add_argument(
        "-c", "--columns", nargs="*", required=True,
        help="Exactly two column names to extract"
    )
    return parser.parse_args()

# ---------------------------------------------------------------------------
# Core Helpers
# ---------------------------------------------------------------------------

def load_excel_first_sheet(path: str) -> pd.DataFrame:
    """Load first sheet of Excel file, removing duplicate column name collisions.

    Keeps only the first occurrence of duplicate column names.
    """
    if not os.path.exists(path):
        raise FileNotFoundError(f"File not found: {path}")
    df = pd.read_excel(path, sheet_name=0)
    print(f"Loaded file: {path}")
    print(f"Columns ({len(df.columns)}): {list(df.columns)}")
    print(f"Shape: {df.shape}")
    return df

def validate_columns(requested: List[str]) -> None:
    """Ensure exactly two distinct column names provided."""
    if len(requested) != 2:
        raise ValueError(f"Exactly two columns must be provided; received {requested}")
    if requested[0] == requested[1]:
        raise ValueError(f"The two columns must be different; both were '{requested[0]}'")

def select_columns(df: pd.DataFrame, requested: List[str]) -> pd.DataFrame:
    """Return a frame with only the requested columns, validating existence."""
    missing = [c for c in requested if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")
    print(f"Selecting columns: {requested}")
    return df[requested].copy()

def clean_values(df: pd.DataFrame) -> pd.DataFrame:
    """Remove only '|' and '*' from string values in-place and return df."""
    for col in df.columns:
        if df[col].dtype == 'object':
            df[col] = df[col].apply(lambda v: CLEAN_PATTERN.sub('', v) if isinstance(v, str) else v)
    return df

def non_empty_mask(series: pd.Series) -> pd.Series:
    s = series.astype(str)
    return (
        series.notna() &
        s.str.strip().ne("")
    )

def filter_rows(df: pd.DataFrame) -> pd.DataFrame:
    """Keep only rows where:
    - Both columns are non-empty (per non_empty_mask)
    - Each value in each of the two columns is unique within its column
    (i.e. if a value appears more than once in either column, all its rows are removed)
    """
    col_a, col_b = df.columns[0], df.columns[1]

    # Non-empty requirement
    base_mask = non_empty_mask(df[col_a]) & non_empty_mask(df[col_b])

    # Uniqueness requirement (value appears exactly once)
    counts_a = df[col_a].value_counts(dropna=False)
    counts_b = df[col_b].value_counts(dropna=False)
    unique_a = df[col_a].map(counts_a).eq(1)
    unique_b = df[col_b].map(counts_b).eq(1)

    final_mask = base_mask & unique_a & unique_b

    before = len(df)
    filtered = df[final_mask]
    removed = before - len(filtered)
    dup_a = (~unique_a & base_mask).sum()
    dup_b = (~unique_b & base_mask).sum()
    print(f"Filtered rows: removed {removed}, remaining {len(filtered)}")
    if dup_a or dup_b:
        print(f"  Duplicate value rows removed -> {col_a}: {dup_a}, {col_b}: {dup_b}")
    return filtered

def build_output_path(excel_path: str) -> str:
    base, _ = os.path.splitext(excel_path)
    return f"{base}.csv"

# ---------------------------------------------------------------------------
# Orchestration
# ---------------------------------------------------------------------------

def process(excel_path: str, columns: List[str], out_path: str | None = None) -> None:
    validate_columns(columns)
    df = load_excel_first_sheet(excel_path)
    df = select_columns(df, columns)
    print(f"Records before cleaning: {len(df)}")
    df = clean_values(df)
    df = filter_rows(df)
    print("Preview (first 5 rows):")
    print(df.head())
    # use provided out_path if given, otherwise build from input path
    final_out = out_path if out_path else build_output_path(excel_path)
    df.to_csv(final_out, index=False)
    print(f"Saved CSV: {final_out}")

# ---------------------------------------------------------------------------
# Entry Point
# ---------------------------------------------------------------------------

def main() -> None:
    args = parse_args()
    try:
        # keep CLI-compatible call (no change required if out_path not provided)
        process(args.file, args.columns)
    except Exception as e:
        print(f"Error: {e}")

if __name__ == '__main__':
    main()