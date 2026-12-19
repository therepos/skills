#!/usr/bin/env python3
"""Write results into a copy of the team's workpaper, and log every cell written.

Usage:
    python record.py selftest
    python record.py show  <workbook.xlsx> [sheet] [first row] [last row]
    python record.py check <workbook.xlsx> <entries.json> [more.json ...]
    python record.py apply <workbook.xlsx> <output folder> <entries.json> [more.json ...]

show   prints the sheets, or the cells of one sheet with their references.
check  tests every entry against the workbook and writes nothing.
apply  writes <name>_filled.xlsx and <name>_fill_log.xlsx into the output folder.
       The workbook you were given is never changed. The filled copy is the team's
       file with only the filled cells changed: the script edits those cells inside
       the file and copies every other part as it is, so charts, drop-downs, data bars,
       comments, shapes and macros are kept.

An entry gives "value" (text or a number) or "date" (a real Excel date, written
as YYYY-MM-DD). An entry writes one cell. The cell must be empty, or the entry must quote the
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

VERSION = "1.3"
LF = chr(10)
CR = chr(13)
BLUE = "0000FF"
CELL_RE = re.compile("^[A-Z]{1,3}[1-9][0-9]{0,6}$")
COLOUR_RE = re.compile("^[0-9A-Fa-f]{6}$")
FIELDS = ("sheet", "cell", "value", "date", "source", "basis", "expect")
DATE_RE = re.compile("^([0-9]{4})-([0-9]{2})-([0-9]{2})$")
DATE_FORMAT = "d mmm yyyy"
DATE_IDS = set(range(14, 23)) | set(range(27, 37)) | {45, 46, 47} | set(range(50, 59))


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


def show(path, sheet=None, first=None, last=None):
    wb = open_book(path)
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
            if isinstance(e.get("value"), str):
                # a cell breaks lines with a line feed only
                e["value"] = e["value"].replace(CR + LF, LF).replace(CR, LF)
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
        if "date" in e:
            m = DATE_RE.match(str(e.get("date") or ""))
            when = None
            if m and "value" not in e:
                try:
                    when = datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
                except ValueError:
                    when = None
            if when is None or when < datetime.date(1900, 3, 1):
                errors.append(f"{w} ({sheet}!{ref}): 'date' must be a real date written as YYYY-MM-DD, from 1900-03-01, "
                              "and the entry must not also give 'value'.")
                continue
            e["value"] = when
        value = e.get("value")
        if isinstance(value, datetime.date):
            pass
        elif isinstance(value, bool) or not isinstance(value, (str, int, float)) or is_blank(value):
            errors.append(f"{w} ({sheet}!{ref}): the value is empty or is not text or a number.")
            continue
        elif isinstance(value, str) and DATE_RE.match(value.strip()):
            warnings.append(f"{w} ({sheet}!{ref}): the value looks like a date but will be written as text. "
                            "Use 'date' in place of 'value' for a real Excel date.")
        if isinstance(value, str) and (bad_chars(value) or len(value) > 32767):
            errors.append(f"{w} ({sheet}!{ref}): the value holds control characters or is longer than a cell allows.")
            continue
        if isinstance(value, float) and (value != value or value in (float("inf"), float("-inf"))):
            errors.append(f"{w} ({sheet}!{ref}): the value is not a finite number.")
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


def shown(v):
    return v.strftime("%d %b %Y") + " (date)" if isinstance(v, datetime.date) else v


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
        row = [n, sheet_ws.title, ref, "" if before is None else str(before), shown(e["value"]),
               str(e["source"]), str(e.get("basis") or ""), e["_by"]]
        for i, v in enumerate(row, 1):
            c = ws.cell(row=4 + n, column=i, value=v)
            c.font = Font(name="Arial", size=10, color=colour if i == 5 else None)
            c.alignment = Alignment(vertical="top", wrap_text=i in (4, 5, 6, 7))
    for col, wdt in zip("ABCDEFGH", (6, 22, 8, 30, 40, 44, 44, 8)):
        ws.column_dimensions[col].width = wdt
    ws.freeze_panes = "A5"
    wb.save(path)


# ---------------------------------------------------------------- writing inside the file
#
# An .xlsx file is a zip of parts: one XML file per sheet, one for the styles, one per
# chart, and so on. apply copies every part as it is, and changes only:
#   - the sheet parts that hold a filled cell: only those cells (and the row and size hints),
#   - the styles part: new entries added at the end for the blue font, nothing changed,
#   - the workbook part: Excel is told to recalculate formulas when the copy is opened.
# Charts, drop-downs, data bars, comments, shapes, pivot tables and macros are never touched.

WS = "[" + chr(32) + chr(9) + chr(10) + chr(13) + "]"
END = "(?=" + WS + "|/|>)"
PFX = "<(([A-Za-z_][A-Za-z0-9_.-]*:)?)"


def xml_text(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def bad_chars(s):
    return [c for c in s if ord(c) < 32 and c not in (chr(9), LF, CR)]


def col_number(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def col_letters(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def split_ref(ref):
    m = re.match("^([A-Z]+)([0-9]+)$", ref)
    return col_number(m.group(1)), int(m.group(2))


def attr(tag, name):
    m = re.search(WS + name + '="([^"]*)"', tag)
    return m.group(1) if m else None


def set_attr(tag, name, value):
    """Set an attribute on an opening tag, keeping everything else in it."""
    if attr(tag, name) is not None:
        return re.sub("(" + WS + name + ')="[^"]*"', lambda m: m.group(1) + '="' + value + '"', tag, count=1)
    m = re.match(PFX + "[A-Za-z]+", tag)
    return tag[: m.end()] + " " + name + '="' + value + '"' + tag[m.end():]


def drop_attr(tag, name):
    return re.sub(WS + name + '="[^"]*"', "", tag, count=1)


def local_name(tag):
    return tag.rsplit("}", 1)[-1]


def part_text(zf, name):
    data = zf.read(name)
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        stop(f"part {name} of the workbook is not stored as UTF-8, so it cannot be edited safely. "
             "Ask the team to open the workbook in Excel and save it.")


def rel_targets(zf, rels_path, base_dir):
    """Relationship id -> (type, part name) from a .rels part."""
    import posixpath
    import xml.etree.ElementTree as ET
    out = {}
    if rels_path not in zf.namelist():
        return out
    for el in ET.fromstring(zf.read(rels_path)):
        if local_name(el.tag) != "Relationship" or el.get("TargetMode") == "External":
            continue
        t = el.get("Target") or ""
        part = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(base_dir, t))
        out[el.get("Id")] = (el.get("Type") or "", part)
    return out


def book_parts(zf):
    """(workbook part, styles part, {sheet name: sheet part})."""
    import posixpath
    import xml.etree.ElementTree as ET
    top = rel_targets(zf, "_rels/.rels", "")
    wb_part = next((p for t, p in top.values() if t.endswith("/officeDocument")), "xl/workbook.xml")
    wb_dir = posixpath.dirname(wb_part)
    rels = rel_targets(zf, posixpath.join(wb_dir, "_rels", posixpath.basename(wb_part) + ".rels"), wb_dir)
    styles = next((p for t, p in rels.values() if t.endswith("/styles")), None)
    sheets = {}
    for el in ET.fromstring(zf.read(wb_part)).iter():
        if local_name(el.tag) != "sheet":
            continue
        rid = next((v for k, v in el.attrib.items() if k.startswith("{") and local_name(k) == "id"), None)
        if rid in rels:
            sheets[el.get("name")] = rels[rid][1]
    return wb_part, styles, sheets


def find_block(xml, name):
    """(prefix, start of opening tag, end of opening tag, start of closing tag, end) of the first <name> element."""
    m = re.search(PFX + name + END + "[^>]*>", xml)
    if not m:
        return None
    p = m.group(1)
    if m.group(0).endswith("/>"):
        return p, m.start(), m.end(), m.end(), m.end()
    close = "</" + p + name + ">"
    c = xml.find(close, m.end())
    if c < 0:
        stop(f"the workbook's {name} part is damaged.")
    return p, m.start(), m.end(), c, c + len(close)


def elements(xml, p, name, start, end):
    """[(start, end, opening tag)] of each <p:name> element between start and end. Elements do not nest."""
    out = []
    pat = re.compile("<" + re.escape(p) + name + END + "[^>]*>")
    close = "</" + p + name + ">"
    i = start
    while True:
        m = pat.search(xml, i, end)
        if not m:
            return out
        tag = m.group(0)
        if tag.endswith("/>"):
            out.append((m.start(), m.end(), tag))
            i = m.end()
        else:
            c = xml.find(close, m.end(), end)
            if c < 0:
                stop(f"a {name} element in the workbook is not closed. Ask for a copy saved by Excel.")
            out.append((m.start(), c + len(close), tag))
            i = c + len(close)


class Styles:
    """Adds 'same style, font in colour X' entries to the end of the styles part."""

    def __init__(self, xml, rgb):
        self.xml = xml
        self.rgb = "FF" + rgb.upper()
        self.made = {}
        self.new_fmts = []
        self.fmt_id = None
        self.new_fonts = []
        self.new_xfs = []
        b = find_block(xml, "fonts")
        x = find_block(xml, "cellXfs")
        if not b or not x:
            stop("the workbook has no font or cell style list. Ask for a copy saved by Excel.")
        self.p = b[0]
        self.fonts = [xml[s:e] for s, e, _t in elements(xml, b[0], "font", b[2], b[3])]
        self.xfs = [xml[s:e] for s, e, _t in elements(xml, x[0], "xf", x[2], x[3])]

    def is_date_format(self, xf):
        nid = attr(xf, "numFmtId")
        nid = int(nid) if nid and nid.isdigit() else 0
        if nid in DATE_IDS:
            return True
        m = re.search("<" + re.escape(self.p) + "numFmt" + END + "[^>]*" + WS + 'numFmtId="' + str(nid) + '"[^>]*>', self.xml)
        if not m:
            return False
        code = attr(m.group(0), "formatCode") or ""
        code = re.sub("&quot;.*?&quot;", "", code)
        while "[" in code and "]" in code[code.index("["):]:
            i = code.index("[")
            code = code[:i] + code[code.index("]", i) + 1:]
        return bool(re.search("[dmyDMY]", code))

    def date_format_id(self):
        if self.fmt_id is None:
            ids = [int(x) for x in re.findall("<" + re.escape(self.p) + "numFmt" + END + "[^>]*?" + WS + 'numFmtId="([0-9]+)"', self.xml)]
            self.fmt_id = max(ids + [163]) + 1
            self.new_fmts.append("<" + self.p + 'numFmt numFmtId="' + str(self.fmt_id) + '" formatCode="' + DATE_FORMAT + '"/>')
        return self.fmt_id

    def blue(self, base, date=False):
        base = base if 0 <= base < len(self.xfs) else 0
        date = date and not self.is_date_format(self.xfs[base])
        key = (base, date)
        if key in self.made:
            return self.made[key]
        xf = self.xfs[base]
        fid = attr(xf, "fontId")
        fid = int(fid) if fid and fid.isdigit() else 0
        font = self.fonts[fid] if fid < len(self.fonts) else "<" + self.p + "font/>"
        p = self.p
        font = re.sub("<" + re.escape(p) + "color" + END + "[^>]*?/>", "", font)
        font = re.sub("<" + re.escape(p) + "color" + END + "[^>]*>.*?</" + re.escape(p) + "color>", "", font, flags=re.S)
        colour = "<" + p + 'color rgb="' + self.rgb + '"/>'
        if font.rstrip().endswith("/>") and "</" + p + "font>" not in font:
            font = re.sub("/>$", ">" + colour + "</" + p + "font>", font.rstrip())
        else:
            font = font.replace("</" + p + "font>", colour + "</" + p + "font>")
        new_fid = len(self.fonts) + len(self.new_fonts)
        self.new_fonts.append(font)
        m = re.match("<" + re.escape(p) + "xf" + END + "[^>]*>", xf)
        head = set_attr(set_attr(m.group(0), "fontId", str(new_fid)), "applyFont", "1")
        if date:
            head = set_attr(set_attr(head, "numFmtId", str(self.date_format_id())), "applyNumberFormat", "1")
        new_xf = head + xf[m.end():]
        idx = len(self.xfs) + len(self.new_xfs)
        self.new_xfs.append(new_xf)
        self.made[key] = idx
        return idx

    def result(self):
        if not self.new_xfs:
            return self.xml
        xml = self.xml
        for name, items, total in (("cellXfs", self.new_xfs, len(self.xfs)), ("fonts", self.new_fonts, len(self.fonts))):
            p, s, oe, cs, _e = find_block(xml, name)
            head = xml[s:oe]
            if head.endswith("/>"):
                stop(f"the workbook's {name} list is empty. Ask for a copy saved by Excel.")
            if attr(head, "count") is not None:
                head = set_attr(head, "count", str(total + len(items)))
            xml = xml[:s] + head + xml[oe:cs] + "".join(items) + xml[cs:]
        if self.new_fmts:
            b = find_block(xml, "numFmts")
            if b and b[2] != b[3]:
                p, s, oe, cs, _e = b
                head = xml[s:oe]
                if attr(head, "count") is not None:
                    head = set_attr(head, "count", str(int(attr(head, "count")) + len(self.new_fmts)))
                xml = xml[:s] + head + xml[oe:cs] + "".join(self.new_fmts) + xml[cs:]
            else:
                if b:
                    xml = xml[:b[1]] + xml[b[4]:]
                m = re.search(PFX + "styleSheet" + END + "[^>]*>", xml)
                xml = (xml[:m.end()] + "<" + self.p + 'numFmts count="' + str(len(self.new_fmts)) + '">'
                       + "".join(self.new_fmts) + "</" + self.p + "numFmts>" + xml[m.end():])
        return xml


def fill_sheet(xml, edits, styles, date1904=False):
    """edits: {cell reference: value}. Returns the new sheet XML."""
    sd = find_block(xml, "sheetData")
    if not sd:
        stop("a sheet has no cell data part. Ask for a copy saved by Excel.")
    p, s0, oe, cs, e0 = sd
    if oe == cs and xml[s0:oe].endswith("/>"):
        xml = xml[:s0] + "<" + p + "sheetData>" + "</" + p + "sheetData>" + xml[e0:]
        p, s0, oe, cs, e0 = find_block(xml, "sheetData")
    col_style = {}
    cb = find_block(xml, "cols")
    if cb and cb[2] != cb[3]:
        for _s, _e, tag in elements(xml, cb[0], "col", cb[2], cb[3]):
            st, lo, hi = attr(tag, "style"), attr(tag, "min"), attr(tag, "max")
            if st and lo and hi:
                for c in range(int(lo), min(int(hi), 16384) + 1):
                    col_style[c] = int(st)
    rows = []
    for rs, re_, tag in elements(xml, p, "row", oe, cs):
        r = attr(tag, "r")
        if r is None:
            stop("this sheet does not number its rows, so cells cannot be placed safely. Ask the team to open it in Excel and save it.")
        rows.append((int(r), rs, re_, tag))
    by_row = {}
    for ref, value in edits.items():
        c, r = split_ref(ref)
        by_row.setdefault(r, {})[c] = (ref, value)
    row_at = {r: (rs, re_, tag) for r, rs, re_, tag in rows}
    nums = sorted(row_at)
    lo_c = hi_c = lo_r = hi_r = None
    for r in sorted(by_row, reverse=True):
        cells = by_row[r]
        if r in row_at:
            rs, re_, tag = row_at[r]
            inner = "" if tag.endswith("/>") else xml[rs + len(tag): re_ - len("</" + p + "row>")]
            open_tag = tag[:-2].rstrip() + ">" if tag.endswith("/>") else tag
        else:
            rs = re_ = next((row_at[n][0] for n in nums if n > r), cs)
            inner, open_tag = "", "<" + p + 'row r="' + str(r) + '">'
            tag = open_tag
        row_style = None
        if attr(tag, "customFormat") in ("1", "true") and attr(tag, "s"):
            row_style = int(attr(tag, "s"))
        found = []
        for s, e, ctag in elements(inner, p, "c", 0, len(inner)):
            ref = attr(ctag, "r")
            if ref is None:
                stop("this sheet does not give every cell its reference, so cells cannot be placed safely. "
                     "Ask the team to open it in Excel and save it.")
            found.append((split_ref(ref)[0], s, e, ctag))
        for c in sorted(cells, reverse=True):
            ref, value = cells[c]
            hit = next((f for f in found if f[0] == c), None)
            if hit:
                _c, s, e, ctag = hit
                if re.search("<" + re.escape(p) + "f" + END, inner[s:e]):
                    stop(f"{ref} holds a formula. Nothing was written.")
                base = int(attr(ctag, "s")) if attr(ctag, "s") else 0
            else:
                s = e = next((f[1] for f in found if f[0] > c), len(inner))
                base = row_style if row_style is not None else col_style.get(c, 0)
            is_date = isinstance(value, datetime.date)
            sid = styles.blue(base, is_date)
            if is_date:
                value = (value - datetime.date(1899, 12, 30)).days - (1462 if date1904 else 0)
            if isinstance(value, (int, float)):
                body = ' s="' + str(sid) + '"><' + p + "v>" + repr(value) + "</" + p + "v></" + p + "c>"
            else:
                text = str(value)
                keep = ' xml:space="preserve"' if text != text.strip() or LF in text else ""
                body = (' s="' + str(sid) + '" t="inlineStr"><' + p + "is><" + p + "t" + keep + ">" + xml_text(text)
                        + "</" + p + "t></" + p + "is></" + p + "c>")
            inner = inner[:s] + "<" + p + 'c r="' + ref + '"' + body + inner[e:]
            lo_c = c if lo_c is None else min(lo_c, c)
            hi_c = c if hi_c is None else max(hi_c, c)
        spans = attr(open_tag, "spans")
        if spans and re.match("^[0-9]+:[0-9]+$", spans):
            a, b = (int(x) for x in spans.split(":"))
            open_tag = set_attr(open_tag, "spans", f"{min(a, min(cells))}:{max(b, max(cells))}")
        xml = xml[:rs] + open_tag + inner + "</" + p + "row>" + xml[re_:]
        lo_r = r if lo_r is None else min(lo_r, r)
        hi_r = r if hi_r is None else max(hi_r, r)
    dm = re.search(PFX + "dimension" + END + "[^>]*>", xml)
    if dm and lo_r is not None:
        ref = attr(dm.group(0), "ref") or ""
        m = re.match("^([A-Z]+)([0-9]+)(:([A-Z]+)([0-9]+))?$", ref)
        if m:
            a_c, a_r = col_number(m.group(1)), int(m.group(2))
            b_c, b_r = (col_number(m.group(4)), int(m.group(5))) if m.group(3) else (a_c, a_r)
            new = (f"{col_letters(min(a_c, lo_c))}{min(a_r, lo_r)}:"
                   f"{col_letters(max(b_c, hi_c))}{max(b_r, hi_r)}")
            xml = xml[:dm.start()] + set_attr(dm.group(0), "ref", new) + xml[dm.end():]
    return xml


def recalc_on_open(xml):
    m = re.search(PFX + "calcPr" + END + "[^>]*>", xml)
    if m:
        return xml[:m.start()] + set_attr(m.group(0), "fullCalcOnLoad", "1") + xml[m.end():]
    p = re.search(PFX + "workbook" + END, xml).group(1)
    at = -1
    for name in ("sheets", "functionGroups", "externalReferences", "definedNames"):
        b = find_block(xml, name)
        if b:
            at = max(at, b[4])
    if at < 0:
        return xml
    return xml[:at] + "<" + p + 'calcPr fullCalcOnLoad="1"/>' + xml[at:]


def strip_for_compare(xml, refs):
    """A sheet part with the given cells, row size hints and the sheet size taken out, for comparing."""
    tail = "[^>]*?(/>|>.*?</(?P=p)c>)"
    for ref in refs:
        xml = re.sub("<(?P<p>([A-Za-z_][A-Za-z0-9_.-]*:)?)c" + END + "[^>]*?" + WS + 'r="' + ref + '"' + tail, "", xml, flags=re.S)
    xml = re.sub(WS + 'spans="[^"]*"', "", xml)
    xml = re.sub(PFX + "dimension" + END + "[^>]*>", "", xml)
    xml = re.sub("(<(?P<p>([A-Za-z_][A-Za-z0-9_.-]*:)?)(row|sheetData)" + END + "[^>]*?)/>",
                 lambda m: m.group(1) + "></" + m.group("p") + m.group(4) + ">", xml)
    xml = re.sub("<(?P<p>([A-Za-z_][A-Za-z0-9_.-]*:)?)row" + WS + 'r="[0-9]+"></(?P=p)row>', "", xml)
    return xml


def strip_styles(xml):
    """The styles part with its font and cell style lists emptied, for comparing."""
    for name in ("fonts", "cellXfs"):
        p, s, oe, cs, _e = find_block(xml, name)
        xml = xml[:s] + drop_attr(xml[s:oe], "count") + xml[cs:]
    b = find_block(xml, "numFmts")
    if b:
        xml = xml[:b[1]] + xml[b[4]:]
    return xml


def lists_of(xml):
    out = []
    for name, item in (("fonts", "font"), ("cellXfs", "xf"), ("numFmts", "numFmt")):
        b = find_block(xml, name)
        out.append([xml[s:e] for s, e, _t in elements(xml, b[0], item, b[2], b[3])] if b else [])
    return out


def strip_calc(xml):
    xml = re.sub(WS + 'fullCalcOnLoad="[^"]*"', "", xml)
    return re.sub(PFX + "calcPr/>", "", xml)


def write_in_place(src, dst, plan, colour):
    """Copy src to dst part by part, changing only the filled cells. Returns the names of the parts changed."""
    import xml.etree.ElementTree as ET
    edits = {}
    for e, ws, ref, _before in plan:
        edits.setdefault(ws.title, {})[ref] = e["value"]
    with zipfile.ZipFile(src) as zf:
        wb_part, styles_part, sheets = book_parts(zf)
        if not styles_part:
            stop("the workbook has no styles part. Ask for a copy saved by Excel.")
        styles = Styles(part_text(zf, styles_part), colour)
        pr = re.search(PFX + "workbookPr" + END + "[^>]*>", part_text(zf, wb_part))
        date1904 = bool(pr) and attr(pr.group(0), "date1904") in ("1", "true")
        changed = {}
        for title, cells in edits.items():
            part = sheets.get(title)
            if not part or part not in zf.namelist():
                stop(f"cannot find the part that holds sheet '{title}'.")
            changed[part] = fill_sheet(part_text(zf, part), cells, styles, date1904).encode("utf-8")
        changed[styles_part] = styles.result().encode("utf-8")
        changed[wb_part] = recalc_on_open(part_text(zf, wb_part)).encode("utf-8")
        for name, data in changed.items():
            try:
                ET.fromstring(data)
            except ET.ParseError as err:
                stop(f"the edited part {name} would not be valid ({err}). Nothing was written.")
        with zipfile.ZipFile(dst, "w") as out:
            for info in zf.infolist():
                data = changed.get(info.filename, zf.read(info.filename))
                zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                zi.compress_type = info.compress_type
                zi.external_attr = info.external_attr
                out.writestr(zi, data)
    return sorted(changed)


def apply(path, out_dir, files):
    wb = open_book(path)
    entries, colour = load_entries(files)
    errors, warnings, plan = check(wb, entries)
    if not report_check(errors, warnings, plan):
        raise SystemExit(1)
    os.makedirs(out_dir, exist_ok=True)
    stem = safe_stem(path)
    ext = ".xlsm" if path.lower().endswith(".xlsm") else ".xlsx"
    out_book = os.path.join(out_dir, stem + "_filled" + ext)
    out_log = os.path.join(out_dir, stem + "_fill_log.xlsx")
    if os.path.abspath(out_book) == os.path.abspath(path):
        stop("the output would overwrite the workbook you were given. Choose another output folder.")
    changed = write_in_place(path, out_book, plan, colour)
    # verify from the saved file
    bad = []
    refs_by_part = {}
    with zipfile.ZipFile(path) as za, zipfile.ZipFile(out_book) as zb:
        wb_part, styles_part, sheets = book_parts(za)
        for e, ws, ref, _b in plan:
            refs_by_part.setdefault(sheets[ws.title], set()).add(ref)
        if za.namelist() != zb.namelist():
            bad.append("the parts of the file changed")
        for name in za.namelist():
            if bad:
                break
            old, new = za.read(name), zb.read(name)
            if name not in changed:
                if old != new:
                    bad.append(f"part {name} should be untouched and is not")
            elif name in refs_by_part:
                refs = refs_by_part[name]
                if strip_for_compare(old.decode("utf-8"), refs) != strip_for_compare(new.decode("utf-8"), refs):
                    bad.append(f"sheet part {name} changed outside the filled cells")
            elif name == styles_part:
                o, n = old.decode("utf-8"), new.decode("utf-8")
                ofl, oxf, onf = lists_of(o)
                nfl, nxf, nnf = lists_of(n)
                if (strip_styles(o) != strip_styles(n) or nfl[:len(ofl)] != ofl or nxf[:len(oxf)] != oxf
                        or nnf[:len(onf)] != onf):
                    bad.append("the existing styles changed")
            elif name == wb_part:
                if strip_calc(old.decode("utf-8")) != strip_calc(new.decode("utf-8")):
                    bad.append("the workbook part changed beyond the recalculation flag")
    targets = {(ws.title, ref): e["value"] for e, ws, ref, _b in plan}
    want_rgb = "FF" + colour.upper()
    if not bad:
        wb2 = openpyxl.load_workbook(out_book, keep_vba=ext == ".xlsm")
        if wb2.sheetnames != wb.sheetnames:
            bad.append("the sheets or their order changed")
        for (title, ref), value in targets.items():
            c1, c2 = wb[title][ref], wb2[title][ref]
            got = c2.value
            is_date = isinstance(value, datetime.date)
            if is_date and isinstance(got, datetime.datetime) and got.time() == datetime.time(0):
                got = got.date()
            if got != value:
                bad.append(f"{title}!{ref} does not hold the value written" + (" as a date" if is_date else ""))
            elif not (c2.font.color is not None and str(c2.font.color.rgb).upper() == want_rgb):
                bad.append(f"{title}!{ref} is not in the fill colour")
            elif c1.has_style and c1.number_format != c2.number_format and not (is_date and not c1.is_date):
                bad.append(f"{title}!{ref} lost its own number format")
    if bad:
        os.remove(out_book)
        print("VERIFY FAILED - the filled copy was deleted:")
        for x in bad[:20]:
            print("  " + x)
        raise SystemExit(1)
    write_log(out_log, os.path.basename(path), plan, colour)
    replaced = sum(1 for p in plan if not is_blank(p[3]))
    with zipfile.ZipFile(path) as a:
        total = len(a.namelist())
    print(f"VERIFY PASSED - {len(targets)} cells written ({replaced} replaced a quoted placeholder). "
          f"{total - len(changed)} of {total} parts of the file are byte for byte the team's, including any charts, "
          "drop-downs, comments and shapes. In the sheets filled, everything but the filled cells is as it was. "
          "Existing styles are unchanged: new ones were added at the end.")
    print("Written cells are in font colour " + colour + ". The original workbook was not changed.")
    print("Excel recalculates formulas when the copy is opened, so it may ask to save on closing.")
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
        ws["E2"] = 0.5
        ws["E2"].number_format = "0.0%"
        ws["E2"].font = Font(name="Arial", size=9, bold=True)
        ws["H2"].number_format = "dd/mm/yyyy"
        # things a rebuild would drop: a chart, a drop-down from another sheet, data bars, a note
        from openpyxl.chart import BarChart, Reference
        from openpyxl.comments import Comment
        from openpyxl.formatting.rule import DataBarRule
        from openpyxl.worksheet.datavalidation import DataValidation
        lists = wb.create_sheet("Lists")
        for i, v in enumerate(("Yes", "No", "N/A"), 1):
            lists.cell(row=i, column=1, value=v)
            lists.cell(row=i, column=2, value=i * 10)
        chart = BarChart()
        chart.add_data(Reference(lists, min_col=2, min_row=1, max_row=3))
        lists.add_chart(chart, "D2")
        dv = DataValidation(type="list", formula1="=Lists!$A$1:$A$3")
        ws.add_data_validation(dv)
        dv.add("C2:C20")
        ws.conditional_formatting.add("A2:A3", DataBarRule(start_type="min", end_type="max", color="638EC6"))
        ws["B2"].comment = Comment("Team note", "Reviewer")
        ws.row_dimensions[12].height = 30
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
            {"sheet": "A301", "cell": "F2", "value": 48300.5, "source": "Payment listing, row 88"},
            {"sheet": "A301", "cell": "B10", "value": "A & B <check>", "source": "s"},
            {"sheet": "A301", "cell": "A12", "value": 7, "source": "s"},
            {"sheet": "A301", "cell": "E2", "value": 0.75, "expect": "0.5", "source": "s"},
            {"sheet": "A301", "cell": "G2", "date": "2025-03-05", "source": "s"},
            {"sheet": "A301", "cell": "G3", "date": "2024-02-29", "source": "s"},
            {"sheet": "A301", "cell": "H2", "date": "2025-12-31", "source": "s"},
        ]
        (errors, warnings, plan), f = run(ok)
        assert not errors and len(plan) == 10 and len(warnings) == 2, (errors, warnings)
        refused = [
            ({"sheet": "A301", "cell": "D3", "value": "x", "source": "s"}, "not empty"),
            ({"sheet": "A301", "cell": "B5", "value": "x", "source": "s"}, "formula"),
            ({"sheet": "A301", "cell": "B7", "value": "x", "source": "s"}, "merged"),
            ({"sheet": "A301", "cell": "C3", "value": "x"}, "no source"),
            ({"sheet": "A301", "cell": "C2", "value": "x", "source": "s", "expect": "Pending"}, "does not match"),
            ({"sheet": "A999", "cell": "C3", "value": "x", "source": "s"}, "no sheet"),
            ({"sheet": "A301", "cell": "C3", "value": "=1+1", "source": "s"}, "starts with"),
            ({"sheet": "A301", "cell": "C3", "value": "a" + chr(7), "source": "s"}, "control characters"),
            ({"sheet": "A301", "cell": "C3", "date": "2025-02-30", "source": "s"}, "real date"),
            ({"sheet": "A301", "cell": "C3", "date": "05/03/2025", "source": "s"}, "real date"),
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
        assert got["F2"].value == 48300.5 and got["B10"].value == "A & B <check>" and got["A12"].value == 7
        assert got["D2"].value.count(LF) == 1
        assert got["G2"].value == datetime.datetime(2025, 3, 5) and got["G2"].number_format == DATE_FORMAT
        assert got["G3"].value == datetime.datetime(2024, 2, 29)
        assert got["H2"].value == datetime.datetime(2025, 12, 31) and got["H2"].number_format == "dd/mm/yyyy"
        e2 = got["E2"]
        assert e2.value == 0.75 and e2.number_format == "0.0%" and e2.font.b and e2.font.sz == 9 and e2.font.name == "Arial"
        assert str(e2.font.color.rgb).upper() == "FF" + BLUE
        with zipfile.ZipFile(src) as za, zipfile.ZipFile(out_book) as zb:
            charts = [n for n in za.namelist() if n.startswith("xl/charts/")]
            assert charts and all(za.read(n) == zb.read(n) for n in charts), "chart part changed"
            comments = [n for n in za.namelist() if "comments" in n]
            assert comments and all(za.read(n) == zb.read(n) for n in comments), "comment part changed"
            part = book_parts(zb)[2]["A301"]
            sheet = zb.read(part).decode("utf-8")
            assert "dataValidation" in sheet and "dataBar" in sheet
            assert "fullCalcOnLoad" in zb.read(book_parts(zb)[0]).decode("utf-8")
        log = openpyxl.load_workbook(out_log).active
        assert log["D5"].value == "TBC" and log["E5"].value == "Yes" and log.max_row == 14
        orig = openpyxl.load_workbook(src)["A301"]
        assert orig["C2"].value == "TBC" and orig["C3"].value is None
        with open(__file__, encoding="utf-8") as fh:
            assert chr(92) not in fh.read(), "this script must hold no backslash"
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    print(f"SELFTEST PASSED - ia-record v{VERSION}")


def main():
    a = sys.argv[1:]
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
        apply(a[1], a[2], a[3:])
    else:
        raise SystemExit(__doc__)


if __name__ == "__main__":
    main()
