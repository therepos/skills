#!/usr/bin/env python3
"""Profile a listing before any audit test is run on it.

Usage:
    python profile_listing.py <file.csv|file.xlsx> [sheet name] [header row number]

Prints: size, columns, blanks, date ranges, totals of amount columns,
candidate key columns, a sample value per column, columns whose values are
two fields joined by a separator, amounts that are a document total repeated
on every line, columns that look alike, fully duplicated rows and months with
no rows.
Reads everything as text first so nothing is silently converted.

This file contains no backslash character. If a viewer shows one, the viewer
added it: remove it before running.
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
        .str.replace(r"^[(](.*)[)]$", lambda m: "-" + m.group(1), regex=True)
        .str.strip()
    )
    return pd.to_numeric(cleaned, errors="coerce")


SEPARATORS = ("|", ";", "~", "^")


def base_name(c):
    """Header without the '.1' that pandas adds to a repeated header, lower case, letters and digits only."""
    import re

    name = re.sub(r"[.][0-9]+$", "", str(c))
    return re.sub(r"[^a-z0-9]", "", name.lower())


def look_alike(text_cols):
    """Pairs of text columns with the same header, or where one column's value sits inside the other's in most rows."""
    out = []
    names = list(text_cols)
    for i, a in enumerate(names):
        for b in names[i + 1:]:
            sa, sb = text_cols[a], text_cols[b]
            both = sa.notna() & sb.notna()
            k = int(both.sum())
            same_header = base_name(a) == base_name(b)
            if k < 20 and not same_header:
                continue
            if not same_header and k > 2000:
                both = both & (both.cumsum() <= 2000)
            xa, xb = sa[both].tolist(), sb[both].tolist()
            m = len(xa)
            if not m:
                if same_header:
                    out.append(f"'{clean(a)}' and '{clean(b)}': same header, never filled in the same row")
                continue
            equal = sum(1 for x, y in zip(xa, xb) if x == y) / m
            inside = sum(1 for x, y in zip(xa, xb) if x != y and len(y) >= 4 and len(x) >= 4 and (y in x or x in y)) / m
            if same_header or inside >= 0.8:
                why = "same header (the repeat is shown with .1)" if same_header else "different headers"
                out.append(
                    f"'{clean(a)}' and '{clean(b)}': {why}; equal in {equal:.0%} of rows, "
                    f"one inside the other in {inside:.0%} (checked {m} rows)"
                )
    return out


def repeated_totals(df, num_cols, group_cols):
    """Amount columns that hold the same value on every row of a group, for the finest column that groups rows."""
    out = []
    for c, nums in num_cols.items():
        if nums.nunique(dropna=True) < 20:
            continue
        for _distinct, g in sorted(group_cols, key=lambda x: -x[0]):
            keys = df[g].astype("string").str.strip()
            sizes = nums.groupby(keys).size()
            multi = sizes[sizes > 1].index
            if len(multi) < 20:
                continue
            spread = nums.groupby(keys).nunique(dropna=False)
            share = float((spread[multi] == 1).mean())
            if share >= 0.95:
                once = nums.groupby(keys).first().sum()
                out.append(
                    f"'{clean(c)}' is the same on every row in {share:.0%} of the {len(multi)} multi-row groups of "
                    f"'{clean(g)}'. Sum over rows {nums.sum():,.2f}; counted once per group {once:,.2f}"
                )
                break
    return out


def clean(c):
    return str(c).replace(chr(13), " ").replace(chr(10), " ")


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
    print("Column | filled | blank | distinct | type guess | detail | sample value")
    date_cols = []
    text_cols = {}
    joined = []
    num_cols = {}
    group_cols = []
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
                num_cols[c] = to_number(s)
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
        sample = ""
        if filled:
            first = str(s.dropna().iloc[0]).replace(chr(13), " ").replace(chr(10), " ")
            sample = first[:40] + ("..." if len(first) > 40 else "")
            if kind == "text" and blank == 0 and n * 0.05 <= distinct < n:
                group_cols.append((distinct, c))
            if kind == "text":
                text_cols[c] = s
                for sep in SEPARATORS:
                    share = float(s.dropna().str.contains(sep, regex=False).mean())
                    if share >= 0.5:
                        joined.append((c, sep, share))
                        break
        name = str(c).replace(chr(13), " ").replace(chr(10), " ")
        print(f"{name} | {filled} | {blank} | {distinct} | {kind} | {detail} | {sample}")
    print()
    if joined:
        print("Joined values (two fields in one column, split before matching on it):")
        for c, sep, share in joined:
            name = str(c).replace(chr(13), " ").replace(chr(10), " ")
            print(f"  '{name}': {share:.0%} of values contain '{sep}'")
    else:
        print("Joined values: none found with the separators " + " ".join(SEPARATORS))
    repeated = repeated_totals(df, num_cols, group_cols)
    if repeated:
        print("Amounts repeated on every line of a document (a document total, not a line amount; add it once per document):")
        for line in repeated:
            print("  " + line)
    else:
        print("Amounts repeated on every line of a document: none found")
    alike = look_alike(text_cols)
    if alike:
        print("Look-alike columns (compare before choosing one for a test):")
        for line in alike:
            print("  " + line)
    else:
        print("Look-alike columns: none found")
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
