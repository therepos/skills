#!/usr/bin/env python3
"""Add rows to a copy of the job's Log.xlsx, so that nobody pastes rows by hand.

Usage:
    python log.py selftest
    python log.py show  <Log.xlsx>
    python log.py check <Log.xlsx> <rows.json> [more.json ...]
    python log.py add   <Log.xlsx> <output folder> <rows.json> [more.json ...]

show   prints each sheet's columns, the values a column accepts, the numbers in use and the state.
check  tests every row and update against the Log and writes nothing.
add    writes a copy of the Log, under the same file name, into the output folder.
       The user uploads it over the Log in the job folder. The Log you were given is never changed.

Rows are only added. An existing row is never rewritten: only its re-check, status and
note columns can be updated, and each update is printed with the value before and after.

This file contains no backslash character. If a viewer shows one, the viewer
added it: remove it before running.
"""
import copy
import datetime
import json
import os
import re
import shutil
import sys
import tempfile

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill
except ImportError:
    raise SystemExit("openpyxl is not installed. Say so to the user and stop.")

VERSION = "1.3"
LF = chr(10)
CR = chr(13)
ROW_SHEETS = ("Requests", "Findings", "Actions")
REQUIRED = {
    "Requests": ["Scope ref", "What we already have", "What is missing or what was found", "Why we need it", "Verified", "Not verified"],
    "Findings": ["Scope ref", "Observation (neutral, no cause)", "Rule (document and clause)", "Count and amount",
                 "Explanations tested and result", "Classification", "Verified", "Not verified"],
    "Actions": ["Action", "Why", "Where (file, tab, cell)"],
    "State": ["Type", "What was decided or changed", "Why"],
}
DEFAULT_STATUS = {"Requests": "Open", "Findings": "Candidate", "Actions": "Open"}
SUMMARY = {"done": "Done so far", "open": "Open now", "do_not_touch": "Do not touch"}
NO_RE = re.compile("^([A-Z][A-Z0-9]{0,3})-([0-9]{1,4})$")
ID_RE = re.compile("(?<![A-Za-z0-9])[STFGM][0-9]{7}[A-Z](?![A-Za-z0-9])")


def stop(msg):
    raise SystemExit("STOPPED: " + msg)


def one_line(v, limit=70):
    if v is None:
        return ""
    s = str(v).replace(CR, " ").replace(LF, " / ")
    return s if len(s) <= limit else s[: limit - 3] + "..."


def blank(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def norm(v):
    return "" if v is None else " ".join(str(v).split())


def open_log(path):
    if not os.path.isfile(path):
        stop("file not found: " + path)
    if not path.lower().endswith(".xlsx"):
        stop("the Log must be an .xlsx workbook.")
    with open(path, "rb") as fh:
        if fh.read(4) != bytes([0x50, 0x4B, 0x03, 0x04]):
            stop("the file is not a workbook Excel has saved as .xlsx, or it has a password.")
    import zipfile
    with zipfile.ZipFile(path) as z:
        extra = sorted({n.split("/")[1] for n in z.namelist()
                        if n.startswith(("xl/charts/", "xl/drawings/", "xl/media/", "xl/embeddings/", "xl/pivotTables/",
                                         "xl/slicers/", "xl/threadedComments/"))})
    if extra:
        stop("the Log holds items this script cannot keep when it saves (" + ", ".join(extra)
             + "). Keep the Log to plain rows: move charts, pictures, pivot tables and threaded comments to another file.")
    wb = openpyxl.load_workbook(path)
    for s in ROW_SHEETS + ("State",):
        if s not in wb.sheetnames:
            stop(f"this is not the job Log: no sheet named '{s}'.")
    return wb


class Table:
    """One table of the Log: where its header is, its columns, its rows."""

    def __init__(self, ws):
        self.ws = ws
        first = "Date and time" if ws.title == "State" else "No"
        self.head = None
        for r in range(1, 41):
            if norm(ws.cell(row=r, column=1).value) == first:
                self.head = r
                break
        if not self.head:
            stop(f"sheet '{ws.title}': no header row starting with '{first}' in the first 40 rows.")
        self.cols = {}
        c = 1
        while not blank(ws.cell(row=self.head, column=c).value):
            self.cols[norm(ws.cell(row=self.head, column=c).value)] = c
            c += 1
        self.width = c - 1
        self.first = self.head + 1
        if self.is_example(self.first):
            self.first += 1
        self.lists = {}
        for dv in ws.data_validations.dataValidation:
            f = str(dv.formula1 or "")
            if dv.type != "list" or not f.startswith('"'):
                continue
            col = openpyxl.utils.cell.coordinate_from_string(str(dv.sqref).split()[0].split(":")[0])[0]
            idx = openpyxl.utils.column_index_from_string(col)
            for name, n in self.cols.items():
                if n == idx:
                    self.lists[name] = [x.strip() for x in f.strip('"').split(",")]

    def is_example(self, r):
        c = self.ws.cell(row=r, column=1)
        return (not blank(c.value)) and bool(c.font and c.font.i)

    def rows(self):
        """(row number, {column: value}) for every filled row below the header, examples left out."""
        out = []
        for r in range(self.first, self.ws.max_row + 1):
            vals = {name: self.ws.cell(row=r, column=n).value for name, n in self.cols.items()}
            if any(not blank(v) for v in vals.values()):
                out.append((r, vals))
        return out

    def next_empty(self):
        rows = self.rows()
        return (rows[-1][0] + 1) if rows else self.first

    def style_row(self, r):
        """Give a row beyond the prepared area the look of the first data row."""
        src = self.first
        if r <= self.ws.max_row and self.ws.cell(row=r, column=1).has_style:
            return
        for c in range(1, self.width + 1):
            self.ws.cell(row=r, column=c)._style = copy.copy(self.ws.cell(row=src, column=c)._style)


def summary_cells(ws):
    out = {}
    for r in range(1, 16):
        label = norm(ws.cell(row=r, column=1).value)
        for key, text in SUMMARY.items():
            if label == text:
                out[key] = ws.cell(row=r, column=2)
    return out


# ---------------------------------------------------------------- show

def show(path):
    wb = open_log(path)
    print(f"Log: {os.path.basename(path)}")
    st = wb["State"]
    for key, cell in summary_cells(st).items():
        print(f"{SUMMARY[key]}: {one_line(cell.value, 300) or '(empty)'}")
    t = Table(st)
    rows = t.rows()
    print(f"State entries: {len(rows)}. Newest first:")
    for r, v in rows[:10]:
        print(f"  {one_line(v.get('Date and time'), 20)} | {v.get('Type')} | {one_line(v.get('What was decided or changed'), 110)} | {v.get('Entered by')}")
    print("  State columns: " + " | ".join(t.cols) + ". Type accepts: " + ", ".join(t.lists.get("Type", [])))
    for s in ROW_SHEETS:
        t = Table(wb[s])
        rows = t.rows()
        print()
        print(f"{s}: {len(rows)} rows. Columns: " + " | ".join(t.cols))
        for name, vals in t.lists.items():
            print(f"  '{name}' accepts: " + ", ".join(vals))
        if "Status" in t.cols:
            tally = {}
            for _r, v in rows:
                k = norm(v.get("Status")) or "(blank)"
                tally[k] = tally.get(k, 0) + 1
            if tally:
                print("  By status: " + ", ".join(f"{k} {n}" for k, n in tally.items()))
        last = {}
        for _r, v in rows:
            m = NO_RE.match(norm(v.get("No")))
            if m:
                last[m.group(1)] = max(last.get(m.group(1), 0), int(m.group(2)))
        if last:
            print("  Highest number in use: " + ", ".join(f"{p}-{n:02d}" for p, n in sorted(last.items())))
    files = wb["Files"] if "Files" in wb.sheetnames else None
    if files:
        n = sum(1 for r in range(5, files.max_row + 1) if not blank(files.cell(row=r, column=1).value)
                and not files.cell(row=r, column=1).font.i)
        print()
        print(f"Files listed: {n}")


# ---------------------------------------------------------------- read the rows files

def load(files):
    rows, updates, summary = [], [], {}
    for f in files:
        if not os.path.isfile(f):
            stop("rows file not found: " + f)
        try:
            with open(f, encoding="utf-8-sig") as fh:
                data = json.load(fh)
        except ValueError as e:
            stop(f"{f} is not valid JSON: {e}")
        if not isinstance(data, dict):
            stop(f"{f}: expected an object with 'by' and 'rows'.")
        by = norm(data.get("by"))
        if not by:
            stop(f"{f}: 'by' is missing. State who is adding the rows, for example P.")
        extra = [k for k in data if k not in ("by", "rows", "updates", "summary")]
        if extra:
            stop(f"{f}: unknown part {', '.join(extra)}. Parts are: by, rows, updates, summary.")
        name = os.path.basename(f)
        for i, r in enumerate(data.get("rows") or [], 1):
            if not isinstance(r, dict):
                stop(f"{name}: row {i} is not an object.")
            rows.append((f"{name} row {i}", by, dict(r)))
        for i, u in enumerate(data.get("updates") or [], 1):
            if not isinstance(u, dict):
                stop(f"{name}: update {i} is not an object.")
            updates.append((f"{name} update {i}", by, dict(u)))
        for k, v in (data.get("summary") or {}).items():
            if k not in SUMMARY:
                stop(f"{name}: summary has no part '{k}'. Parts are: {', '.join(SUMMARY)}.")
            summary[k] = v
    if not rows and not updates and not summary:
        stop("nothing to add.")
    return rows, updates, summary


def check(wb, rows, updates, summary):
    errors, warnings, plan_rows, plan_updates = [], [], [], []
    tables = {s: Table(wb[s]) for s in ROW_SHEETS + ("State",)}
    existing = {}
    seen_text = {}
    for s in ROW_SHEETS:
        for r, v in tables[s].rows():
            no = norm(v.get("No"))
            if no:
                existing[no] = (s, r)
            key = tuple(norm(v.get(c)) for c in tables[s].cols if c not in ("No", "Date", "Logged by", "Status", "Planner re-check", "Note"))
            seen_text[(s, key)] = no
    new_nos = {}
    today = datetime.datetime.now()
    for where, by, r in rows:
        s = r.pop("sheet", None)
        if s not in tables:
            errors.append(f"{where}: 'sheet' must be one of {', '.join(tables)}.")
            continue
        t = tables[s]
        unknown = [k for k in r if k not in t.cols]
        if unknown:
            errors.append(f"{where} ({s}): no column named {', '.join(unknown)}. Columns are: {' | '.join(t.cols)}.")
            continue
        vals = {k: v for k, v in r.items() if not blank(v)}
        bad_type = [k for k, v in vals.items() if isinstance(v, (dict, list, bool))]
        if bad_type:
            errors.append(f"{where} ({s}): {', '.join(bad_type)} must be text or a number.")
            continue
        if s == "State":
            vals.setdefault("Date and time", today.strftime("%d %b %Y %H:%M"))
            vals.setdefault("Entered by", by)
        else:
            vals.setdefault("Logged by", by)
            vals.setdefault("Date", today.strftime("%d %b %Y"))
            if "Status" in t.cols:
                vals.setdefault("Status", DEFAULT_STATUS[s])
            no = norm(vals.get("No"))
            m = NO_RE.match(no)
            if not m:
                errors.append(f"{where} ({s}): 'No' is missing or not in the form A1-03.")
                continue
            if m.group(1) != norm(vals["Logged by"]):
                errors.append(f"{where} ({s}): number {no} does not start with the prefix of '{vals['Logged by']}'.")
                continue
            if no in existing:
                errors.append(f"{where} ({s}): number {no} is already in the Log ({existing[no][0]} row {existing[no][1]}). "
                              "If this is the same row, drop it. If it is new, give it the next number.")
                continue
            if no in new_nos:
                errors.append(f"{where} ({s}): number {no} is also used by {new_nos[no]}.")
                continue
            new_nos[no] = where
            vals["No"] = no
        missing = [c for c in REQUIRED[s] if c in t.cols and blank(vals.get(c))]
        if missing:
            errors.append(f"{where} ({s} {vals.get('No', '')}): empty: {', '.join(missing)}.")
            continue
        bad = [f"{c} = '{vals[c]}' (accepts {', '.join(t.lists[c])})" for c in t.lists if c in vals and norm(vals[c]) not in t.lists[c]]
        if bad:
            errors.append(f"{where} ({s} {vals.get('No', '')}): " + "; ".join(bad) + ".")
            continue
        hit = [c for c, v in vals.items() if ID_RE.search(str(v))]
        if hit:
            errors.append(f"{where} ({s} {vals.get('No', '')}): {', '.join(hit)} holds what looks like an identity number. "
                          "Keep personal data out of the Log. Refer to the workpaper row instead.")
            continue
        if s != "State":
            key = tuple(norm(vals.get(c)) for c in t.cols if c not in ("No", "Date", "Logged by", "Status", "Planner re-check", "Note"))
            if (s, key) in seen_text:
                warnings.append(f"{where} ({s} {vals['No']}): same text as {seen_text[(s, key)] or 'another row'}. Check it is not logged twice.")
            seen_text[(s, key)] = vals["No"]
        plan_rows.append((s, vals))
    for where, by, u in updates:
        s = u.pop("sheet", None)
        no = norm(u.pop("No", None))
        if s not in ROW_SHEETS:
            errors.append(f"{where}: 'sheet' must be one of {', '.join(ROW_SHEETS)}.")
            continue
        t = tables[s]
        if no not in existing or existing[no][0] != s:
            if no in new_nos:
                errors.append(f"{where}: {no} is added in this same run. Put the values in the row itself.")
            else:
                errors.append(f"{where}: no row numbered '{no}' in {s}.")
            continue
        allowed = [c for c in t.cols if c in t.lists or c == "Note"]
        allowed = [c for c in allowed if c != "Classification"]
        badcol = [k for k in u if k not in allowed]
        if badcol or not u:
            errors.append(f"{where} ({s} {no}): only these can be updated: {', '.join(allowed)}. "
                          "Anything else is corrected by adding a new row that refers to this one.")
            continue
        bad = [f"{c} = '{u[c]}' (accepts {', '.join(t.lists[c])})" for c in u if c in t.lists and norm(u[c]) not in t.lists[c]]
        if bad:
            errors.append(f"{where} ({s} {no}): " + "; ".join(bad) + ".")
            continue
        plan_updates.append((s, existing[no][1], no, u, by))
    for k, v in summary.items():
        if blank(v) or isinstance(v, (dict, list)):
            errors.append(f"summary '{k}' is empty or not text.")
        elif ID_RE.search(str(v)):
            errors.append(f"summary '{k}' holds what looks like an identity number.")
    return errors, warnings, plan_rows, plan_updates


def report(errors, warnings, plan_rows, plan_updates, summary):
    for x in errors:
        print("error: " + x)
    for x in warnings:
        print("warn: " + x)
    tally = {}
    for s, _v in plan_rows:
        tally[s] = tally.get(s, 0) + 1
    if errors:
        print(f"CHECK FAILED - {len(errors)} errors. Nothing was written.")
        return False
    print("CHECK PASSED - rows to add: " + (", ".join(f"{s} {n}" for s, n in tally.items()) or "none")
          + f"; updates {len(plan_updates)}; summary parts {len(summary)}; warnings {len(warnings)}.")
    return True


# ---------------------------------------------------------------- add

def body(wb):
    """Every filled row of the row sheets and of State, as text, for the before and after comparison."""
    out = {}
    for s in ROW_SHEETS + ("State",):
        t = Table(wb[s])
        out[s] = [tuple(norm(v.get(c)) for c in t.cols) for _r, v in t.rows()]
    return out


def add(path, out_dir, files):
    wb = open_log(path)
    rows, updates, summary = load(files)
    errors, warnings, plan_rows, plan_updates = check(wb, rows, updates, summary)
    if not report(errors, warnings, plan_rows, plan_updates, summary):
        raise SystemExit(1)
    if os.path.abspath(out_dir) == os.path.abspath(os.path.dirname(path) or "."):
        stop("the output folder holds the Log you were given. Choose another folder, so that the original is not overwritten.")
    before = body(wb)
    tables = {s: Table(wb[s]) for s in ROW_SHEETS + ("State",)}
    # updates first, against the row numbers of the Log as given
    for s, r, no, u, by in plan_updates:
        t = tables[s]
        for c, v in u.items():
            cell = t.ws.cell(row=r, column=t.cols[c])
            old = cell.value
            if c == "Note" and not blank(old):
                v = str(old).rstrip() + LF + f"[{by}] " + str(v)
            cell.value = v
            print(f"  updated {s} {no}, {c}: [{one_line(old, 40)}] -> [{one_line(v, 60)}]")
    # State: newest entries go on top, older entries move down
    new_state = [v for s, v in plan_rows if s == "State"]
    if new_state:
        t = tables["State"]
        old = [v for _r, v in t.rows()]
        allrows = list(reversed(new_state)) + old
        for i, v in enumerate(allrows):
            r = t.first + i
            t.style_row(r)
            for c, n in t.cols.items():
                t.ws.cell(row=r, column=n).value = v.get(c)
    for s in ROW_SHEETS:
        t = tables[s]
        r = t.next_empty()
        for sheet, v in plan_rows:
            if sheet != s:
                continue
            t.style_row(r)
            for c, val in v.items():
                t.ws.cell(row=r, column=t.cols[c]).value = val
            r += 1
    cells = summary_cells(wb["State"])
    for k, v in summary.items():
        if k not in cells:
            stop(f"the State sheet has no '{SUMMARY[k]}' line.")
        print(f"  {SUMMARY[k]}: [{one_line(cells[k].value, 50)}] -> [{one_line(v, 80)}]")
        cells[k].value = v
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, os.path.basename(path))
    wb.save(out)
    # verify from the saved file
    after = body(openpyxl.load_workbook(out))
    bad = []
    upd = {(s, no) for s, _r, no, _u, _by in plan_updates}
    for s in ROW_SHEETS + ("State",):
        t = tables[s]
        want = len(before[s]) + sum(1 for sh, _v in plan_rows if sh == s)
        if len(after[s]) != want:
            bad.append(f"{s}: {len(after[s])} rows, expected {want}")
        cols = list(t.cols)
        fixed = [i for i, c in enumerate(cols) if not (c in t.lists or c == "Note")] if s != "State" else list(range(len(cols)))
        old_keys = sorted(tuple(row[i] for i in fixed) for row in before[s])
        new_keys = [tuple(row[i] for i in fixed) for row in after[s]]
        pool = list(new_keys)
        lost = 0
        for k in old_keys:
            if k in pool:
                pool.remove(k)
            else:
                lost += 1
        if lost:
            bad.append(f"{s}: {lost} rows that were in the Log are missing or changed")
    if bad:
        os.remove(out)
        print("VERIFY FAILED - the copy was deleted:")
        for b in bad:
            print("  " + b)
        raise SystemExit(1)
    n = {s: sum(1 for sh, _v in plan_rows if sh == s) for s in ROW_SHEETS + ("State",)}
    print("VERIFY PASSED - added: " + ", ".join(f"{s} {k}" for s, k in n.items() if k)
          + f"; updated {len(plan_updates)}; every row that was in the Log is still there.")
    print("LOG UPDATED")
    print("HAND OVER THIS FILE - give it as a download link, exactly like this:")
    print(f"  [{os.path.basename(out)}](sandbox:{os.path.abspath(out)})")
    print("Tell the user: upload it to the job folder and choose Replace. SharePoint keeps the earlier version in the version history.")
    print("Tell the user: if anyone changed the Log in SharePoint after you read it, this copy does not have that change. Say when you read it.")
    return out


# ---------------------------------------------------------------- selftest

def make_log(path):
    wb = openpyxl.Workbook()
    st = wb.active
    st.title = "State"
    st["A1"] = "State of the job"
    for r, k in zip((4, 5, 6), SUMMARY.values()):
        st.cell(row=r, column=1, value=k)
    heads = ["Date and time", "Type", "What was decided or changed", "Why", "What it affects", "Entered by"]
    for i, h in enumerate(heads, 1):
        st.cell(row=16, column=i, value=h)
    st["A17"] = "18 Dec 2026 09:00"
    st["A17"].font = Font(italic=True)
    st["A18"] = "18 Dec 2026 10:00"
    st["B18"] = "Decision"
    st["C18"] = "Old entry"
    st["D18"] = "Because"
    st["F18"] = "P"
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type="list", formula1='"Decision,Change,Correction,Status"')
    st.add_data_validation(dv)
    dv.add("B18:B119")
    spec = {
        "Requests": (["No", "Logged by", "Date", "Scope ref", "Workpaper or test", "What we already have",
                      "What is missing or what was found", "Why we need it", "Verified", "Not verified",
                      "Planner re-check", "Status", "Note"], {"Planner re-check": "Accepted,Sent back,Dropped", "Status": "Open,Sent,Answered,Closed,Dropped"}),
        "Findings": (["No", "Logged by", "Date", "Scope ref", "Observation (neutral, no cause)", "Rule (document and clause)",
                      "Count and amount", "Explanations tested and result", "Classification", "Verified", "Not verified",
                      "Planner re-check", "Status", "Note"], {"Classification": "Real exception,Explained", "Status": "Candidate,Confirmed,Dropped,Reported"}),
        "Actions": (["No", "Logged by", "Date", "Action", "Why", "Where (file, tab, cell)", "Status"], {"Status": "Open,Done"}),
    }
    for name, (heads, lists) in spec.items():
        ws = wb.create_sheet(name)
        for i, h in enumerate(heads, 1):
            ws.cell(row=4, column=i, value=h)
            ws.cell(row=6, column=i).fill = PatternFill("solid", fgColor="FFFF00")
        ws["A5"] = "A1-01"
        ws["A5"].font = Font(italic=True)
        for col, vals in lists.items():
            d = DataValidation(type="list", formula1='"' + vals + '"')
            ws.add_data_validation(d)
            letter = openpyxl.utils.get_column_letter(heads.index(col) + 1)
            d.add(f"{letter}6:{letter}200")
    wb.create_sheet("Files")
    wb.save(path)


def selftest():
    tmp = tempfile.mkdtemp(prefix="ia_log_")
    try:
        log = os.path.join(tmp, "Log.xlsx")
        make_log(log)

        def run(data, name="r.json"):
            f = os.path.join(tmp, name)
            with open(f, "w", encoding="utf-8") as fh:
                json.dump(data, fh)
            return f

        req = {"sheet": "Requests", "No": "A1-01", "Logged by": "A1", "Scope ref": "S2", "What we already have": "x",
               "What is missing or what was found": "y", "Why we need it": "z", "Verified": "v", "Not verified": "n"}
        act = {"sheet": "Actions", "No": "A2-01", "Logged by": "A2", "Action": "a", "Why": "w", "Where (file, tab, cell)": "f"}
        state = {"sheet": "State", "Type": "Decision", "What was decided or changed": "New entry", "Why": "Because"}
        f1 = run({"by": "P", "rows": [req, state], "summary": {"open": "Two requests"}}, "a1.json")
        f2 = run({"by": "P", "rows": [act]}, "a2.json")
        saved = sys.stdout
        sys.stdout = open(os.devnull, "w")
        try:
            out = add(log, os.path.join(tmp, "out"), [f1, f2])
            # second run on the updated Log: a clash, a bad value, an identity number, then an update
            wb = open_log(out)
            cases = [
                (dict(req), "already in the Log"),
                (dict(req, No="A1-02", Status="Pending"), "accepts"),
                (dict(req, No="A1-02", **{"Why we need it": "for S1234567D"}), "identity number"),
                (dict(req, No="A2-02"), "does not start with the prefix"),
                (dict(req, No="A1-02", **{"Verified": ""}), "empty"),
                (dict(req, No="A1-02", Colour="x"), "no column named"),
            ]
            for row, word in cases:
                e, _w, _p, _u = check(wb, [("t", "P", dict(row))], [], {})
                assert len(e) == 1 and word in e[0], (word, e)
            e, _w, _p, _u = check(wb, [], [("t", "P", {"sheet": "Requests", "No": "A1-01", "Scope ref": "S9"})], {})
            assert len(e) == 1 and "only these can be updated" in e[0], e
            f3 = run({"by": "P", "updates": [{"sheet": "Requests", "No": "A1-01", "Planner re-check": "Accepted", "Status": "Sent", "Note": "sent 19 Dec"}],
                      "rows": [dict(req, No="A1-02")]}, "a3.json")
            out2 = add(out, os.path.join(tmp, "out2"), [f3])
        finally:
            sys.stdout.close()
            sys.stdout = saved
        wb = openpyxl.load_workbook(out2)
        r = wb["Requests"]
        assert r["A6"].value == "A1-01" and r["L6"].value == "Sent" and r["K6"].value == "Accepted" and r["M6"].value == "sent 19 Dec"
        assert r["A7"].value == "A1-02" and r["L7"].value == "Open" and r["A5"].value == "A1-01"
        assert wb["Actions"]["A6"].value == "A2-01" and wb["Actions"]["G6"].value == "Open"
        s = wb["State"]
        assert s["C18"].value == "New entry" and s["C19"].value == "Old entry" and s["F18"].value == "P" and s["B5"].value == "Two requests"
        assert openpyxl.load_workbook(log)["Requests"]["A6"].value is None
        with open(__file__, encoding="utf-8") as fh:
            assert chr(92) not in fh.read(), "this script must hold no backslash"
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    print(f"SELFTEST PASSED - ia-coordinate v{VERSION}")


def main():
    a = sys.argv[1:]
    if not a:
        raise SystemExit(__doc__)
    if a[0] == "selftest":
        selftest()
    elif a[0] == "show" and len(a) == 2:
        show(a[1])
    elif a[0] == "check" and len(a) >= 3:
        wb = open_log(a[1])
        rows, updates, summary = load(a[2:])
        errors, warnings, plan_rows, plan_updates = check(wb, rows, updates, summary)
        if not report(errors, warnings, plan_rows, plan_updates, summary):
            raise SystemExit(1)
    elif a[0] == "add" and len(a) >= 4:
        add(a[1], a[2], a[3:])
    else:
        raise SystemExit(__doc__)


if __name__ == "__main__":
    main()
