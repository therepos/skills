#!/usr/bin/env python3
"""Build a client-ready internal audit report (.docx) from JSON. Schema: ref/report_schema.md
Usage: python build_report.py report.json out.docx   (requires python-docx)"""
import sys, json
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr(); s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), hexcolor); tcPr.append(s)
def run(par, text, size=10, bold=False, italic=False, color=None):
    r = par.add_run(text); r.font.name = "Arial"; r.font.size = Pt(size); r.bold = bold; r.italic = italic
    if color: r.font.color.rgb = RGBColor.from_string(color)
def table(doc, headers, rows):
    t = doc.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]; c.text = ""; run(c.paragraphs[0], h, 9, True); shade(c, "D9E2F3")
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row): cells[i].text = ""; run(cells[i].paragraphs[0], str(v), 9)
    return t

def finding(doc, f):
    p = doc.add_paragraph(); run(p, f"{f['ref']}  {f['title']}", 11, True, color="1F3864"); p.paragraph_format.keep_with_next = True
    run(doc.add_paragraph(), f"Rating: {f['rating']}    Issue type: {f['type']}", italic=True)
    def label(t):
        p = doc.add_paragraph(); run(p, t, 10, True); p.paragraph_format.keep_with_next = True; p.paragraph_format.space_before = Pt(6)
    label("Observation")
    for x in f["obs"]:
        if isinstance(x, dict):
            p = doc.add_paragraph(); p.paragraph_format.left_indent = Inches(0.25); run(p, x["sub"])
        else: run(doc.add_paragraph(), x)
    label("Risk")
    for x in (f["risk"] if isinstance(f["risk"], list) else [f["risk"]]): run(doc.add_paragraph(), x)
    label("Recommendation")
    for x in f["rec"]:
        p = doc.add_paragraph(); p.paragraph_format.left_indent = Inches(0.25); run(p, x)
    label("Management action plan")
    for x in [f.get("mgmt", "Management comments: [Placeholder]"), f.get("person", "Person responsible: [Placeholder]"), f.get("date", "Implementation date: [Placeholder]")]:
        run(doc.add_paragraph(), x)

def main(src, out):
    d = json.load(open(src, encoding="utf-8"))
    doc = Document(); doc.styles["Normal"].font.name = "Arial"; doc.styles["Normal"].font.size = Pt(10)
    def h1(t): p = doc.add_paragraph(); run(p, t, 14, True, color="1F3864"); p.paragraph_format.space_before = Pt(12)
    run(doc.add_paragraph(), d["client"], 16, True, color="1F3864")
    run(doc.add_paragraph(), d.get("title", "Internal Audit Report"), 14, True)
    if d.get("subtitle"): run(doc.add_paragraph(), d["subtitle"], 11)
    for k in ["period", "report_date", "status"]:
        if d.get(k): run(doc.add_paragraph(), f"{k.replace('_',' ').capitalize()}: {d[k]}")
    all_f = [f for s in d.get("sections", []) for f in s["findings"]] + d.get("followup", {}).get("findings", [])
    rc = {}
    for f in all_f: rc[f["rating"]] = rc.get(f["rating"], 0) + 1
    h1("1. Executive summary")
    for x in d.get("exec_summary", []): run(doc.add_paragraph(), x)
    run(doc.add_paragraph(), f"The review identified {len(all_f)} findings: {rc.get('High',0)} rated High, {rc.get('Medium',0)} rated Medium and {rc.get('Low',0)} rated Low.")
    if d.get("rating_definitions"): run(doc.add_paragraph(), d["rating_definitions"], italic=True)
    h1("2. Summary of findings")
    table(doc, ["Ref", "Finding", "Rating"], [[f["ref"], f["title"], f["rating"]] for f in all_f])
    for s in d.get("sections", []):
        doc.add_page_break(); h1(s["heading"])
        for f in s["findings"]: finding(doc, f)
    fu = d.get("followup")
    if fu:
        doc.add_page_break(); h1(fu.get("heading", "Follow up of prior findings"))
        if fu.get("intro"): run(doc.add_paragraph(), fu["intro"])
        if fu.get("rows"): table(doc, fu["rows"][0], fu["rows"][1:]); doc.add_paragraph()
        for f in fu.get("findings", []): finding(doc, f)
    if d.get("appendix"):
        h1("Appendix: Scope and approach")
        for x in d["appendix"]: run(doc.add_paragraph(), x)
    fp = doc.sections[0].footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(fp, f"{d['client']} | {d.get('title','Internal Audit Report')}", 8, color="808080")
    doc.save(out); print("saved", out)

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
