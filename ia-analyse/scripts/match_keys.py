#!/usr/bin/env python3
"""Check the key between two listings before a test joins them.

Usage:
    python match_keys.py <file A> <key column A> <file B> <key column B> [amount column A] [amount column B] [--show]

A file is a CSV or a workbook. For one sheet of a workbook write file.xlsx::Sheet name.
Give column names exactly as in the header row (row 1).

Prints, for each side: rows, blank keys, distinct keys, keys on more than one row.
Then how the keys meet: in both, only in A, only in B, as written and again after
cleaning (case, spaces, leading zeros, a trailing .0). With amount columns it also
compares the totals per key.

Keys are counted and never printed, because a key is often an identity number.
--show prints up to 10 keys of each group: use it only when the key is not personal data.

This file contains no backslash character. If a viewer shows one, the viewer
added it: remove it before running.
"""
import sys
import warnings

import pandas as pd

warnings.filterwarnings("ignore")


def load(spec, cols):
    path, _, sheet = spec.partition("::")
    cols = [c for c in cols if c]
    if path.lower().endswith((".xlsx", ".xlsm", ".xls")):
        df = pd.read_excel(path, sheet_name=sheet or 0, dtype=str).dropna(how="all")
    else:
        df = None
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                head = pd.read_csv(path, dtype=str, encoding=enc, nrows=0)
                missing = [c for c in cols if c not in head.columns]
                if missing:
                    break
                df = pd.read_csv(path, dtype=str, encoding=enc, usecols=cols, low_memory=False)
                break
            except UnicodeDecodeError:
                continue
        if df is None:
            head_cols = ", ".join(str(c) for c in head.columns)
            raise SystemExit(f"{path}: column not found. Columns are: {head_cols}")
    missing = [c for c in cols if c not in df.columns]
    if missing:
        raise SystemExit(f"{spec}: no column named {', '.join(missing)}. Columns are: " + ", ".join(str(c) for c in df.columns))
    # a row with a blank key still counts: only rows blank in every column of the file were left out
    return df[cols]


def to_number(s):
    cleaned = (
        s.astype("string").str.replace(",", "", regex=False)
        .str.replace("$", "", regex=False)
        .str.replace(r"^[(](.*)[)]$", lambda m: "-" + m.group(1), regex=True)
        .str.strip()
    )
    return pd.to_numeric(cleaned, errors="coerce")


def tidy(s):
    s = s.astype("string").str.strip()
    return s.mask(s == "")


def cleaned(s):
    s = s.str.upper().str.replace(" ", "", regex=False)
    s = s.str.replace("[.]0$", "", regex=True).str.replace("^0+(?=.)", "", regex=True)
    return s


def side(name, keys):
    rows = len(keys)
    blank = int(keys.isna().sum())
    counts = keys.dropna().value_counts()
    multi = counts[counts > 1]
    print(f"{name}: rows {rows:,}; blank key {blank:,}; distinct keys {len(counts):,}; "
          f"keys on more than one row {len(multi):,} (covering {int(multi.sum()):,} rows)")
    return counts


def meet(label, ka, kb, show):
    a, b = set(ka.dropna().unique()), set(kb.dropna().unique())
    both, only_a, only_b = a & b, a - b, b - a
    rows_a = int(ka.isin(only_a).sum())
    rows_b = int(kb.isin(only_b).sum())
    print(f"{label}: in both {len(both):,} keys; only in A {len(only_a):,} keys ({rows_a:,} rows); "
          f"only in B {len(only_b):,} keys ({rows_b:,} rows)")
    if show:
        for nm, grp in (("only in A", only_a), ("only in B", only_b)):
            if grp:
                print(f"    {nm}, first 10: " + ", ".join(sorted(grp)[:10]))
    return both, only_a, only_b


def main():
    args = [x for x in sys.argv[1:] if x != "--show"]
    show = "--show" in sys.argv[1:]
    if len(args) not in (4, 6):
        raise SystemExit(__doc__)
    fa, ca, fb, cb = args[:4]
    aa, ab = (args[4], args[5]) if len(args) == 6 else (None, None)
    A = load(fa, [ca, aa])
    B = load(fb, [cb, ab])
    ka, kb = tidy(A[ca]), tidy(B[cb])
    print(f"A = {fa}, key '{ca}'" + (f", amount '{aa}'" if aa else ""))
    print(f"B = {fb}, key '{cb}'" + (f", amount '{ab}'" if ab else ""))
    print()
    cnt_a = side("A", ka)
    cnt_b = side("B", kb)
    one_a, one_b = bool((cnt_a <= 1).all()), bool((cnt_b <= 1).all())
    shape = {(True, True): "one row to one row", (True, False): "one row in A to many in B",
             (False, True): "many rows in A to one in B", (False, False): "many to many"}[(one_a, one_b)]
    print(f"Shape of the join: {shape}." + (" A join on this key repeats rows. Add up each side per key first."
                                            if not (one_a and one_b) else ""))
    print()
    both, only_a, only_b = meet("Keys as written", ka, kb, show)
    ca2, cb2 = cleaned(ka), cleaned(kb)
    both2, only_a2, only_b2 = meet("Keys cleaned   ", ca2, cb2, False)
    if (len(both2), len(only_a2), len(only_b2)) != (len(both), len(only_a), len(only_b)):
        print("  The two lines differ: the key is written differently in the two files (case, spaces, leading zeros or .0).")
        print("  Read sample values of both columns, clean the key, and say that you did.")
        if len(set(ca2.dropna().unique())) != len(set(ka.dropna().unique())) or len(set(cb2.dropna().unique())) != len(set(kb.dropna().unique())):
            print("  Cleaning also merges keys that were distinct within one file. Check that they are the same thing.")
        use_clean = True
    else:
        print("  Cleaning the keys changes nothing.")
        use_clean = False
    if aa:
        na, nb = to_number(A[aa]), to_number(B[ab])
        bad_a, bad_b = int((na.isna() & tidy(A[aa]).notna()).sum()), int((nb.isna() & tidy(B[ab]).notna()).sum())
        if use_clean:
            ka, kb, both, only_a, only_b = ca2, cb2, both2, only_a2, only_b2
            print()
            print("The amounts below are compared on the cleaned keys.", end="")
        ta = na.groupby(ka).sum()
        tb = nb.groupby(kb).sum()
        print()
        print(f"Amounts: total A {na.sum():,.2f} ({len(A):,} rows); total B {nb.sum():,.2f} ({len(B):,} rows)")
        if bad_a or bad_b:
            print(f"  Values that are not numbers: A {bad_a:,}; B {bad_b:,}. They are left out of the totals.")
        print(f"  Rows with a blank key: A {na[ka.isna()].sum():,.2f}; B {nb[kb.isna()].sum():,.2f}")
        idx = sorted(both)
        da = ta.reindex(idx).fillna(0)
        db = tb.reindex(idx).fillna(0)
        diff = (da - db).round(2)
        off = diff[diff != 0]
        print(f"  Keys in both: A {da.sum():,.2f}; B {db.sum():,.2f}; "
              f"keys where the totals differ {len(off):,} (A higher on {int((off > 0).sum()):,}, by {abs(off[off > 0].sum()):,.2f}; "
              f"B higher on {int((off < 0).sum()):,}, by {abs(off[off < 0].sum()):,.2f})")
        print(f"  Only in A: {ta.reindex(sorted(only_a)).sum():,.2f}. Only in B: {tb.reindex(sorted(only_b)).sum():,.2f}")
        print("  Tie-out: blank key + keys in both + only in one file = the total of that file.")
    print()
    print("A key only in one file is a flag, not an exception. First check the period and the extraction date of both files.")


if __name__ == "__main__":
    main()
