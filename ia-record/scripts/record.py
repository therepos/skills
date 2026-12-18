#!/usr/bin/env python3
"""Write results into a copy of the team's workpaper, and log every cell written.

Usage:
    python record.py selftest
    python record.py show  <workbook.xlsx> [sheet] [first row] [last row]
    python record.py check <workbook.xlsx> <entries.json> [more.json ...]
    python record.py apply <workbook.xlsx> <output folder> <entries.json> [more.json ...] [--force]

show   prints the sheets, or the cells of one sheet with their references.
check  tests every entry against the workbook and writes nothing.
apply  writes <name>_filled.xlsx and <name>_fill_log.xlsx into the output folder.
       The workbook you were given is never changed.

An entry writes one cell. The cell must be empty, or the entry must quote the
text now in it ("expect"). A formula is never replaced. Every entry needs a source.

This file contains no backslash character. If a viewer shows one, the viewer
added it: remove it before running.
"""
import datetime
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter, range_boundaries
except ImportError:
    raise SystemExit("openpyxl is not installed. Say so to the user and stop.")

VERSION = "1.0"
LF = chr(10)
CR = chr(13)
BLUE = "0000FF"
CELL_RE = re.compile("^[A-Z]{1,3}[1-9][0-9]{0,6}$")
COLOUR_RE = re.compile("^[0-9A-Fa-f]{6}$")
FIELDS = ("sheet", "cell", "value", "source", "basis", "expect")


def stop(msg):
    raise SystemExit("STOPPED: " + msg)


def one_line(v, limit=70):
    if v is None:
        return ""
    s = str(v).replace(CR, " ").replace(LF, " / ")
    return s if len(s) <= limit else s[: limit - 3] + "..."


def is_blank(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def norm(v):
    """Text of a cell for comparing: line ends and outer spaces ignored."""
    if v is None:
        return ""
    return " ".join(str(v).replace(CR, LF).split())


def file_kind(path):
    with open(path, "rb") as fh:
        head = fh.read(8)
    if head[:4] == bytes([0x50, 0x4B, 0x03, 0x04]):
        return "zip"
    if head[:8] == bytes([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]):
        return "ole"
    return "other"


def open_book(path):
    if not os.path.isfile(path):
        stop("file not found: " + path)
    low = path.lower()
    if not low.endswith((".xlsx", ".xlsm")):
        stop("only .xlsx and .xlsm workbooks can be filled. Ask the user to save a copy as .xlsx.")
    kind = file_kind(path)
    if kind == "ole":
        stop("the workbook is protected with a password or is in the old .xls format. "
             "Ask the user to save a copy as .xlsx with no password.")
    if kind != "zip":
        stop("the file is not a workbook Excel has saved as .xlsx.")
    return openpyxl.load_workbook(path, keep_vba=low.endswith(".xlsm"))


def not_kept(path):
    """Things a script cannot keep when it saves a workbook."""
    out = []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        if any(n.startswith("xl/embeddings/") for n in names):
            out.append("embedded files (documents inserted as objects) would be dropped")
        if any(n.startswith("xl/threadedComments/") for n in names):
            out.append("Excel 365 threaded comments would become plain notes or be dropped")
        if any(n.lower().endswith((".emf", ".wmf")) for n in names if n.startswith("xl/media/")):
            out.append("pictures in EMF or WMF format would be dropped")
        if any(n.startswith("xl/slicers/") for n in names):
            out.append("slicers would be dropped")
        shapes = 0
        for n in names:
            if n.startswith("xl/drawings/drawing") and n.endswith(".xml"):
                shapes += z.read(n).count(b"<xdr:sp ")
        if shapes:
            out.append(f"{shapes} text boxes or shapes would be dropped")
    return out


def merged_map(ws):
    """cell reference -> anchor reference, for every cell inside a merged range."""
    m = {}
    for rng in ws.merged_cells.ranges:
        c1, r1, c2, r2 = range_boundaries(str(rng))
        anchor = f"{get_column_letter(c1)}{r1}"
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                m[f"{get_column_letter(c)}{r}"] = anchor
    return m


def picture_counts(wb):
    return {ws.title: len(getattr(ws, "_images", [])) for ws in wb.worksheets}


def snapshot(wb):
    snap = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    snap[(ws.title, c.coordinate)] = c.value
    return snap


# ---------------------------------------------------------------- show

def show(path, sheet=None, first=None, last=None):
    wb = open_book(path)
    for line in not_kept(path):
        print("NOTE: " + line + " if this workbook is filled by script.")
    if not sheet:
        print(f"Workbook: {os.path.basename(path)}")
        print("Sheet | state | rows | columns | filled cells | formulas | pictures")
        for ws in wb.worksheets:
            filled = formulas = 0
            for row in ws.iter_rows():
                for c in row:
                    if c.value is not None:
                        filled += 1
                        if c.data_type == "f":
                            formulas += 1
            print(f"{ws.title} | {ws.sheet_state} | {ws.max_row} | {ws.max_column} | {filled} | {formulas} | "
                  f"{len(getattr(ws, '_images', []))}")
        print()
        print("Next: show one sheet with: show <workbook> <sheet> [first row] [last row]")
        return
    if sheet not in wb.sheetnames:
        stop(f"no sheet named '{sheet}'. Sheets: " + ", ".join(wb.sheetnames))
    ws = wb[sheet]
    r1 = int(first) if first else 1
    r2 = int(last) if last else ws.max_row
    mm = merged_map(ws)
    print(f"Sheet: {sheet}   rows {r1} to {r2} of {ws.max_row}   columns A to {get_column_letter(ws.max_column)}")
    print("Each line is one row: cell=value. [f] marks a formula. A merged range is shown once, at its first cell.")
    print("A cell that is not listed is empty.")
    for row in ws.iter_rows(min_row=r1, max_row=r2):
        parts = []
        for c in row:
            if c.value is None:
                continue
            ref = c.coordinate
            tag = "[f]" if c.data_type == "f" else ""
            parts.append(f"{ref}{tag}={one_line(c.value)}")
        if parts:
            print("  " + " | ".join(parts))
    if mm:
        rngs = [str(r) for r in ws.merged_cells.ranges
                if r1 <= range_boundaries(str(r))[1] <= r2]
        if rngs:
            print("Merged ranges (write to the first cell only): " + ", ".join(sorted(rngs)[:200]))
    pics = len(getattr(ws, "_images", []))
    if pics:
        print(f"Pictures on this sheet: {pics}. They are kept. This script does not read them.")


# ---------------------------------------------------------------- entries

def load_entries(files):
    entries = []
    by = None
    colour = BLUE
    for f in files:
        if not os.path.isfile(f):
            stop("entries file not found: " + f)
        try:
            with open(f, encoding="utf-8-sig") as fh:
                data = json.load(fh)
        except ValueError as e:
            stop(f"{f} is not valid JSON: {e}")
        if not isinstance(data, dict) or not isinstance(data.get("entries"), list):
            stop(f'{f}: expected an object with "by" and a list "entries".')
        if not str(data.get("by") or "").strip():
            stop(f'{f}: "by" is missing. State who made the entries, for example "A1".')
        by = by or str(data["by"]).strip()
        if data.get("colour"):
            if not COLOUR_RE.match(str(data["colour"])):
                stop(f'{f}: "colour" must be six hex digits, for example 0000FF.')
            colour = str(data["colour"]).upper()
        for i, e in enumerate(data["entries"], 1):
            if not isinstance(e, dict):
                stop(f"{f}: entry {i} is not an object.")
            e = dict(e)
            e["_where"] = f"{os.path.basename(f)} entry {i}"
            e["_by"] = str(data["by"]).strip()
            entries.append(e)
    if not entries:
        stop("no entries to write.")
    return entries, colour


def check(wb, entries):
    """Return (errors, warnings, plan). plan rows: (entry, ws, cell, before)."""
    errors, warnings, plan = [], [], []
    seen = {}
    maps = {}
    for e in entries:
        w = e["_where"]
        extra = [k for k in e if not k.startswith("_") and k not in FIELDS]
        if extra:
            errors.append(f"{w}: unknown field {', '.join(extra)}. Fields are: {', '.join(FIELDS)}.")
            continue
        sheet = e.get("sheet")
        ref = str(e.get("cell") or "").replace("$", "").upper()
        if sheet not in wb.sheetnames:
            errors.append(f"{w}: no sheet named '{sheet}'.")
            continue
        if not CELL_RE.match(ref):
            errors.append(f"{w}: '{e.get('cell')}' is not one cell reference such as H46.")
            continue
        ws = wb[sheet]
        value = e.get("value")
        if isinstance(value, bool) or not isinstance(value, (str, int, float)) or is_blank(value):
            errors.append(f"{w} ({sheet}!{ref}): the value is empty or is not text or a number.")
            continue
        if isinstance(value, str) and value.lstrip().startswith("="):
            errors.append(f"{w} ({sheet}!{ref}): the value starts with '='. This script writes results, not formulas.")
            continue
        if is_blank(e.get("source")):
            errors.append(f"{w} ({sheet}!{ref}): no source. State the file and the location in it.")
            continue
        key = (sheet, ref)
        if key in seen:
            errors.append(f"{w} ({sheet}!{ref}): the same cell is also written by {seen[key]}.")
            continue
        seen[key] = w
        if sheet not in maps:
            maps[sheet] = merged_map(ws)
        anchor = maps[sheet].get(ref)
        if anchor and anchor != ref:
            errors.append(f"{w} ({sheet}!{ref}): the cell is inside a merged range. Write to its first cell, {anchor}.")
            continue
        cell = ws[ref]
        before = cell.value
        if cell.data_type == "f":
            errors.append(f"{w} ({sheet}!{ref}): the cell holds a formula ({one_line(before, 50)}). A formula is never replaced.")
            continue
        expect = e.get("expect")
        if is_blank(before):
            if not is_blank(expect):
                errors.append(f"{w} ({sheet}!{ref}): 'expect' says the cell holds [{one_line(expect, 50)}] but it is empty. "
                              "Check the sheet and the cell.")
                continue
        else:
            if is_blank(expect):
                errors.append(f"{w} ({sheet}!{ref}): the cell is not empty. It holds [{one_line(before, 60)}]. "
                              "Write to an empty cell, or quote this text in 'expect' if it is a placeholder to replace.")
                continue
            if norm(expect) != norm(before):
                errors.append(f"{w} ({sheet}!{ref}): 'expect' does not match the cell. It holds [{one_line(before, 60)}].")
                continue
            warnings.append(f"{w} ({sheet}!{ref}): replaces [{one_line(before, 60)}]. Confirm it is a placeholder, not the team's work.")
        if ref and (cell.row > ws.max_row + 50 or cell.column > ws.max_column + 10):
            warnings.append(f"{w} ({sheet}!{ref}): the cell is far outside the used area of the sheet "
                            f"(A1 to {get_column_letter(ws.max_column)}{ws.max_row}). Check the reference.")
        if ws.protection.sheet:
            warnings.append(f"{w} ({sheet}!{ref}): the sheet is protected in Excel. The script can still write to it.")
        plan.append((e, ws, ref, before))
    return errors, warnings, plan


def report_check(errors, warnings, plan):
    for x in errors:
        print("error: " + x)
    for x in warnings:
        print("warn: " + x)
    per = {}
    for e, ws, ref, before in plan:
        per[ws.title] = per.get(ws.title, 0) + 1
    for s, n in per.items():
        print(f"  {s}: {n} cells")
    if errors:
        print(f"CHECK FAILED - {len(errors)} errors. Nothing was written.")
        return False
    print(f"CHECK PASSED - {len(plan)} cells to write, {len(warnings)} warnings.")
    return True


# ---------------------------------------------------------------- apply

def safe_stem(path):
    stem = os.path.splitext(os.path.basename(path))[0]
    stem = re.sub("[^A-Za-z0-9._-]+", "_", stem).strip("_")
    return stem or "workbook"


def write_log(path, source_name, plan, colour):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Fill log"
    ws["A1"] = "Cells written by script into a copy of " + source_name
    ws["A1"].font = Font(name="Arial", bold=True, size=11)
    ws["A2"] = ("Written " + datetime.datetime.now().strftime("%d %b %Y %H:%M")
                + ". Every other cell of the workbook is unchanged. Review each row against its source before relying on it.")
    ws["A2"].font = Font(name="Arial", size=10)
    head = ["No", "Sheet", "Cell", "Before", "After", "Source (file and location)", "Basis", "By"]
    for i, h in enumerate(head, 1):
        c = ws.cell(row=4, column=i, value=h)
        c.font = Font(name="Arial", bold=True, size=10)
    for n, (e, sheet_ws, ref, before) in enumerate(plan, 1):
        row = [n, sheet_ws.title, ref, "" if before is None else str(before), e["value"],
               str(e["source"]), str(e.get("basis") or ""), e["_by"]]
        for i, v in enumerate(row, 1):
            c = ws.cell(row=4 + n, column=i, value=v)
            c.font = Font(name="Arial", size=10, color=colour if i == 5 else None)
            c.alignment = Alignment(vertical="top", wrap_text=i in (4, 5, 6, 7))
    for col, wdt in zip("ABCDEFGH", (6, 22, 8, 30, 40, 44, 44, 8)):
        ws.column_dimensions[col].width = wdt
    ws.freeze_panes = "A5"
    wb.save(path)


def apply(path, out_dir, files, force=False):
    wb = open_book(path)
    entries, colour = load_entries(files)
    errors, warnings, plan = check(wb, entries)
    if not report_check(errors, warnings, plan):
        raise SystemExit(1)
    lost = not_kept(path)
    if lost and not force:
        print("CANNOT BE KEPT - the workbook holds items a script cannot keep when it saves:")
        for line in lost:
            print("  " + line)
        print("Nothing was written. Tell the user exactly what is listed. They can remove or move those items in Excel "
              "and run again, or accept the loss. Use --force only if the user says so.")
        raise SystemExit(1)
    before_snap = snapshot(wb)
    before_pics = picture_counts(wb)
    targets = {}
    for e, ws, ref, before in plan:
        cell = ws[ref]
        cell.value = e["value"]
        f = cell.font
        cell.font = Font(name=f.name, size=f.sz, bold=f.b, italic=f.i, underline=f.u, strike=f.strike,
                         vertAlign=f.vertAlign, charset=f.charset, family=f.family, scheme=f.scheme, color=colour)
        targets[(ws.title, ref)] = e["value"]
    os.makedirs(out_dir, exist_ok=True)
    stem = safe_stem(path)
    ext = ".xlsm" if path.lower().endswith(".xlsm") else ".xlsx"
    out_book = os.path.join(out_dir, stem + "_filled" + ext)
    out_log = os.path.join(out_dir, stem + "_fill_log.xlsx")
    if os.path.abspath(out_book) == os.path.abspath(path):
        stop("the output would overwrite the workbook you were given. Choose another output folder.")
    wb.save(out_book)
    # verify from the saved file
    wb2 = openpyxl.load_workbook(out_book, keep_vba=ext == ".xlsm")
    after_snap = snapshot(wb2)
    bad = []
    for key, v in targets.items():
        if after_snap.get(key) != v:
            bad.append(f"{key[0]}!{key[1]} does not hold the value written")
    others_before = {k: v for k, v in before_snap.items() if k not in targets}
    others_after = {k: v for k, v in after_snap.items() if k not in targets}
    if others_before != others_after:
        diff = [k for k in set(others_before) | set(others_after) if others_before.get(k) != others_after.get(k)]
        bad.append(f"{len(diff)} other cells changed, for example {diff[0][0]}!{diff[0][1]}")
    if wb2.sheetnames != wb.sheetnames:
        bad.append("the sheets or their order changed")
    after_pics = picture_counts(wb2)
    if after_pics != before_pics:
        bad.append("the number of pictures changed")
    if bad:
        os.remove(out_book)
        print("VERIFY FAILED - the filled copy was deleted:")
        for b in bad:
            print("  " + b)
        raise SystemExit(1)
    write_log(out_log, os.path.basename(path), plan, colour)
    replaced = sum(1 for p in plan if not is_blank(p[3]))
    print(f"VERIFY PASSED - {len(targets)} cells written ({replaced} replaced a quoted placeholder), "
          f"{len(others_after)} other filled cells unchanged, {sum(after_pics.values())} pictures kept.")
    if lost:
        print("FORCED - these were lost in the copy, as the user accepted: " + "; ".join(lost))
    print("Written cells are in font colour " + colour + ". The original workbook was not changed.")
    print("FILL APPLIED")
    print("HAND OVER THESE FILES - in a chat, give each one as a download link, exactly like this "
          "(a bare path is not a link the user can open):")
    for p in (out_book, out_log):
        print(f"  [{os.path.basename(p)}](sandbox:{os.path.abspath(p)})")
    return out_book, out_log


# ---------------------------------------------------------------- selftest

def selftest():
    tmp = tempfile.mkdtemp(prefix="ia_record_")
    try:
        src = os.path.join(tmp, "Test sheet (team).xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "A301"
        ws["A1"] = "S/N"
        ws["B1"] = "Sample"
        ws["C1"] = "Attribute A"
        ws["D1"] = "Remarks"
        ws["A2"] = 1
        ws["B2"] = "PO 0412"
        ws["C2"] = "TBC"
        ws["A3"] = 2
        ws["B3"] = "PO 0519"
        ws["D3"] = "Team note. Do not change."
        ws["A5"] = "Total"
        ws["B5"] = "=COUNTA(B2:B3)"
        ws.merge_cells("A7:D7")
        ws["A7"] = "Conclusion:"
        wb.save(src)

        def run(entries):
            f = os.path.join(tmp, "e.json")
            with open(f, "w", encoding="utf-8") as fh:
                json.dump({"by": "A1", "entries": entries}, fh)
            book = open_book(src)
            ents, _colour = load_entries([f])
            return check(book, ents), f

        ok = [
            {"sheet": "A301", "cell": "C2", "value": "Yes", "expect": "TBC", "source": "Approval.msg, email of 5 Mar 2025"},
            {"sheet": "A301", "cell": "C3", "value": "No", "source": "Order form, page 1", "basis": "approval 5 Mar, order 3 Mar"},
            {"sheet": "A301", "cell": "D2", "value": "Approved by the Director." + LF + "Limit S$50,000.", "source": "DOA para 4.2"},
        ]
        (errors, warnings, plan), f = run(ok)
        assert not errors and len(plan) == 3 and len(warnings) == 1, (errors, warnings)
        refused = [
            ({"sheet": "A301", "cell": "D3", "value": "x", "source": "s"}, "not empty"),
            ({"sheet": "A301", "cell": "B5", "value": "x", "source": "s"}, "formula"),
            ({"sheet": "A301", "cell": "B7", "value": "x", "source": "s"}, "merged"),
            ({"sheet": "A301", "cell": "C3", "value": "x"}, "no source"),
            ({"sheet": "A301", "cell": "C2", "value": "x", "source": "s", "expect": "Pending"}, "does not match"),
            ({"sheet": "A999", "cell": "C3", "value": "x", "source": "s"}, "no sheet"),
            ({"sheet": "A301", "cell": "C3", "value": "=1+1", "source": "s"}, "starts with"),
        ]
        for entry, word in refused:
            (errors, _w, _p), _f = run([entry])
            assert len(errors) == 1 and word in errors[0], (word, errors)
        (errors, _w, _p), _f = run([ok[1], dict(ok[1])])
        assert len(errors) == 1 and "same cell" in errors[0], errors
        (_e, _w, _p), f = run(ok)
        saved = sys.stdout
        sys.stdout = open(os.devnull, "w")
        try:
            out_book, out_log = apply(src, os.path.join(tmp, "out"), [f])
        finally:
            sys.stdout.close()
            sys.stdout = saved
        assert " " not in os.path.basename(out_book) and "(" not in os.path.basename(out_book)
        got = openpyxl.load_workbook(out_book)["A301"]
        assert got["C2"].value == "Yes" and got["C3"].value == "No"
        assert got["D3"].value == "Team note. Do not change." and got["B5"].value == "=COUNTA(B2:B3)"
        assert got["C2"].font.color is not None and got["C2"].font.color.rgb.endswith(BLUE)
        assert "A7:D7" in [str(r) for r in got.merged_cells.ranges]
        log = openpyxl.load_workbook(out_log).active
        assert log["D5"].value == "TBC" and log["E5"].value == "Yes" and log.max_row == 7
        orig = openpyxl.load_workbook(src)["A301"]
        assert orig["C2"].value == "TBC" and orig["C3"].value is None
        with open(__file__, encoding="utf-8") as fh:
            assert chr(92) not in fh.read(), "this script must hold no backslash"
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    print(f"SELFTEST PASSED - ia-record v{VERSION}")


def main():
    a = [x for x in sys.argv[1:] if x != "--force"]
    force = "--force" in sys.argv[1:]
    if not a:
        raise SystemExit(__doc__)
    cmd = a[0]
    if cmd == "selftest":
        selftest()
    elif cmd == "show" and 2 <= len(a) <= 5:
        show(*a[1:])
    elif cmd == "check" and len(a) >= 3:
        wb = open_book(a[1])
        entries, _colour = load_entries(a[2:])
        errors, warnings, plan = check(wb, entries)
        if not report_check(errors, warnings, plan):
            raise SystemExit(1)
    elif cmd == "apply" and len(a) >= 4:
        apply(a[1], a[2], a[3:], force)
    else:
        raise SystemExit(__doc__)


if __name__ == "__main__":
    main()
