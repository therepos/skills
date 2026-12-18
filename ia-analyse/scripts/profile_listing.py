#!/usr/bin/env python3
"""Profile a listing before any audit test is run on it.

Usage:
    python profile_listing.py <file.csv|file.xlsx> [sheet name] [header row number] [--stream]

Prints: size, columns, blanks, date ranges, totals of amount columns,
candidate key columns, a sample value per column, columns whose values are
two fields joined by a separator, amounts that are a document total repeated
on every line, columns that look alike, fully duplicated rows and months with
no rows.
Reads everything as text first so nothing is silently converted.

A CSV file of 200 MB or more, or any CSV with --stream, is read in parts so it
fits in memory. The stream profile gives rows, columns, blanks, type, totals,
date ranges, rows per month and distinct values. It says which checks it skipped.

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


STREAM_BYTES = 200 * 1024 * 1024
CHUNK_ROWS = 200000
DISTINCT_CAP = 1000000


def stream_profile(path, header_row=1):
    """Profile a large CSV in parts. Same figures as the full profile for the checks it runs."""
    import math
    import os

    h = max(int(header_row) - 1, 0)
    reader = None
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            pd.read_csv(path, header=h, dtype=str, encoding=enc, nrows=1000)
            with open(path, encoding=enc) as fh:
                for _line in fh:
                    pass
            reader = pd.read_csv(path, header=h, dtype=str, encoding=enc, chunksize=CHUNK_ROWS)
            break
        except UnicodeDecodeError:
            continue
    if reader is None:
        raise SystemExit("Could not read the file with common encodings.")
    cols = None
    st = {}
    n = 0
    for chunk in reader:
        chunk = chunk.dropna(how="all")
        n += len(chunk)
        if cols is None:
            cols = list(chunk.columns)
            for c in cols:
                st[c] = dict(filled=0, num=0, sums=[], lo=None, hi=None, neg=0, zero=0, whole=True, dates=0,
                             dlo=None, dhi=None, months={}, distinct=set(), capped=False, sample="", try_date=None)
        for c in cols:
            a = st[c]
            s = chunk[c].astype("string").str.strip()
            s = s.mask(s == "").dropna()
            if not len(s):
                continue
            if not a["sample"]:
                first = clean(s.iloc[0])
                a["sample"] = first[:40] + ("..." if len(first) > 40 else "")
            a["filled"] += len(s)
            if not a["capped"]:
                a["distinct"].update(s.unique().tolist())
                if len(a["distinct"]) > DISTINCT_CAP:
                    a["capped"] = True
                    a["distinct"] = set()
            nums = to_number(s)
            good = nums.dropna()
            a["num"] += len(good)
            if len(good):
                a["sums"].append(float(good.sum()))
                a["lo"] = float(good.min()) if a["lo"] is None else min(a["lo"], float(good.min()))
                a["hi"] = float(good.max()) if a["hi"] is None else max(a["hi"], float(good.max()))
                a["neg"] += int((good < 0).sum())
                a["zero"] += int((good == 0).sum())
                if a["whole"] and not bool((good % 1 == 0).all()):
                    a["whole"] = False
            if a["try_date"] is None:
                a["try_date"] = len(good) / len(s) < 0.5
            if a["try_date"]:
                dates = pd.to_datetime(s, errors="coerce", dayfirst=True).dropna()
                a["dates"] += len(dates)
                if len(dates):
                    a["dlo"] = dates.min() if a["dlo"] is None else min(a["dlo"], dates.min())
                    a["dhi"] = dates.max() if a["dhi"] is None else max(a["dhi"], dates.max())
                    for per, v in dates.dt.to_period("M").value_counts().items():
                        a["months"][per] = a["months"].get(per, 0) + int(v)
                elif a["filled"] == len(s):
                    a["try_date"] = False
    if cols is None:
        raise SystemExit("The file has no rows.")
    print(f"File: {path}")
    print(f"Size: {os.path.getsize(path) / 1024 / 1024:,.1f} MB. Read in parts of {CHUNK_ROWS:,} rows (stream profile).")
    print(f"Rows (excluding header and fully blank rows): {n}")
    print(f"Columns: {len(cols)}")
    print()
    print("Column | filled | blank | distinct | type guess | detail | sample value")
    month_lines = []
    for c in cols:
        a = st[c]
        filled = a["filled"]
        distinct = f"more than {DISTINCT_CAP:,}" if a["capped"] else str(len(a["distinct"]))
        kind, detail = "text", ""
        if filled:
            if a["num"] / filled >= 0.98:
                kind = "number"
                detail = (f"sum {math.fsum(a['sums']):,.2f}; min {a['lo']:,.2f}; max {a['hi']:,.2f}; "
                          f"negative {a['neg']}; zero {a['zero']}")
            elif a["dates"] / filled >= 0.98:
                kind = "date"
                detail = f"{a['dlo'].date()} to {a['dhi'].date()}"
                month_lines.append((c, a["months"]))
            elif a["num"] / filled >= 0.5:
                kind = "mixed"
                detail = f"{filled - a['num']} values are not numbers"
            key_like = kind == "text" or (kind == "number" and a["whole"])
            if key_like and not a["capped"] and len(a["distinct"]) == filled == n:
                detail = (detail + "; " if detail else "") + "unique in every row (possible key)"
            elif key_like and a["capped"] and filled == n:
                detail = (detail + "; " if detail else "") + "may be a key: check it is unique with match_keys.py"
        print(f"{clean(c)} | {filled} | {n - filled} | {distinct} | {kind} | {detail} | {a['sample']}")
    for c, months in month_lines:
        if len(months) < 2:
            continue
        keys = sorted(months)
        full = pd.period_range(keys[0], keys[-1], freq="M")
        missing = [str(p) for p in full if p not in months]
        print()
        print(f"Rows per month by '{clean(c)}': " + ", ".join(f"{p}: {months[p]}" for p in keys))
        print("Months with no rows: " + (", ".join(missing) if missing else "none"))
    print()
    print("NOT CHECKED in a stream profile: fully duplicated rows, joined values, amounts repeated on every line of a")
    print("document, and look-alike columns. Check each of these yourself on the columns the test will use, and say so.")
    print("Note: dates were read day first. Check the range above looks right.")
    print("Note: this profile describes the file. It does not prove the file is complete.")


def main():
    import os

    args = [x for x in sys.argv[1:] if x != "--stream"]
    stream = "--stream" in sys.argv[1:]
    if len(args) < 1:
        raise SystemExit(__doc__)
    path = args[0]
    sheet = args[1] if len(args) > 1 and args[1] else None
    header_row = args[2] if len(args) > 2 else 1
    is_book = path.lower().endswith((".xlsx", ".xlsm", ".xls"))
    if not is_book and (stream or os.path.getsize(path) >= STREAM_BYTES):
        stream_profile(path, header_row)
        return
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
