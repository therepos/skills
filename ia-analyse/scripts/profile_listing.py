#!/usr/bin/env python3
"""Profile a listing before any audit test is run on it.

Usage:
    python profile_listing.py <file.csv|file.xlsx> [sheet name] [header row number]

Prints: size, columns, blanks, date ranges, totals of amount columns,
candidate key columns, fully duplicated rows and months with no rows.
Reads everything as text first so nothing is silently converted.
"""
import sys
import warnings

import pandas as pd

warnings.filterwarnings("ignore")


def load(path, sheet=None, header_row=1):
    h = max(int(header_row) - 1, 0)
    if path.lower().endswith((".xlsx", ".xlsm", ".xls")):
        return pd.read_excel(path, sheet_name=sheet or 0, header=h, dtype=str)
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return pd.read_csv(path, header=h, dtype=str, encoding=enc, low_memory=False)
        except UnicodeDecodeError:
            continue
    raise SystemExit("Could not read the file with common encodings.")


def to_number(s):
    cleaned = (
        s.str.replace(",", "", regex=False)
        .str.replace("$", "", regex=False)
        .str.replace(r"^\((.*)\)$", r"-\1", regex=True)
        .str.strip()
    )
    return pd.to_numeric(cleaned, errors="coerce")


def main():
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    path = sys.argv[1]
    sheet = sys.argv[2] if len(sys.argv) > 2 and sys.argv[2] else None
    header_row = sys.argv[3] if len(sys.argv) > 3 else 1
    df = load(path, sheet, header_row)
    df = df.dropna(how="all")
    n = len(df)
    print(f"File: {path}")
    if sheet:
        print(f"Sheet: {sheet}")
    print(f"Rows (excluding header and fully blank rows): {n}")
    print(f"Columns: {len(df.columns)}")
    print(f"Fully duplicated rows: {int(df.duplicated(keep=False).sum())}")
    print()
    print("Column | filled | blank | distinct | type guess | detail")
    date_cols = []
    for c in df.columns:
        s = df[c].astype("string").str.strip()
        s = s.mask(s == "")
        filled = int(s.notna().sum())
        blank = n - filled
        distinct = int(s.nunique(dropna=True))
        detail = ""
        kind = "text"
        whole = False
        if filled:
            nums = to_number(s.dropna())
            share_num = nums.notna().mean()
            dates = pd.to_datetime(s.dropna(), errors="coerce", dayfirst=True)
            share_date = dates.notna().mean()
            if share_num >= 0.98:
                kind = "number"
                whole = bool((nums.dropna() % 1 == 0).all())
                detail = (
                    f"sum {nums.sum():,.2f}; min {nums.min():,.2f}; max {nums.max():,.2f}; "
                    f"negative {int((nums < 0).sum())}; zero {int((nums == 0).sum())}"
                )
            elif share_date >= 0.98:
                kind = "date"
                detail = f"{dates.min().date()} to {dates.max().date()}"
                date_cols.append((c, dates))
            elif share_num >= 0.5:
                kind = "mixed"
                detail = f"{int(nums.isna().sum())} values are not numbers"
            key_like = kind == "text" or (kind == "number" and whole)
            if key_like and distinct == filled == n:
                detail = (detail + "; " if detail else "") + "unique in every row (possible key)"
        print(f"{c} | {filled} | {blank} | {distinct} | {kind} | {detail}")
    for c, dates in date_cols:
        months = dates.dt.to_period("M").value_counts().sort_index()
        if len(months) < 2:
            continue
        full = pd.period_range(months.index.min(), months.index.max(), freq="M")
        missing = [str(p) for p in full if p not in months.index]
        print()
        print(f"Rows per month by '{c}': " + ", ".join(f"{p}: {v}" for p, v in months.items()))
        print("Months with no rows: " + (", ".join(missing) if missing else "none"))
    print()
    print("Note: dates were read day first. Check the range above looks right.")
    print("Note: this profile describes the file. It does not prove the file is complete.")


if __name__ == "__main__":
    main()
