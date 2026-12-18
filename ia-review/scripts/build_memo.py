#!/usr/bin/env python3
"""Build the partner review memo (.docx) from a findings JSON. See ref/memo_template.md for the JSON shape.
Usage: python build_memo.py findings.json out.docx
Requires python-docx."""
import sys, json
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr(); s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), hexcolor); tcPr.append(s)

def run(par, text, size=10, bold=False, italic=False, color=None):
    r = par.add_run(text); r.font.name = "Arial"; r.font.size = Pt(size); r.bold = bold; r.italic = italic
    if color: r.font.color.rgb = RGBColor.from_string(color)
    return r

def main(src, out):
    d = json.load(open(src, encoding="utf-8"))
    doc = Document()
    st = doc.styles["Normal"]; st.font.name = "Arial"; st.font.size = Pt(10)
    run(doc.add_paragraph(), d["client"], 16, True, color="1F3864")
    run(doc.add_paragraph(), f"Internal Audit: {d['scope']}", 13, True)
    run(doc.add_paragraph(), "Partner Review of Workpaper and Reportable Findings", 11)
    for k, v in [("Audit period", d["period"]), ("Workpaper reviewed", d["workpaper"]), ("Review date", d["date"]), ("Status", "Draft for engagement team clearance and management discussion")]:
        run(doc.add_paragraph(), f"{k}: {v}")
    def h1(t): run(doc.add_paragraph(), t, 14, True, color="1F3864")
    def h2(t): run(doc.add_paragraph(), t, 11, True, color="1F3864")
    h1("1. Basis of review")
    for para in d["basis"]: run(doc.add_paragraph(), para)
    rc = {"High": 0, "Medium": 0, "Low": 0}
    for f in d["findings"]: rc[f["rating"]] = rc.get(f["rating"], 0) + 1
    h1("2. Summary of findings")
    run(doc.add_paragraph(), f"{len(d['findings'])} reportable findings: {rc.get('High',0)} High, {rc.get('Medium',0)} Medium, {rc.get('Low',0)} Low.")
    run(doc.add_paragraph(), d.get("rating_definitions", "Rating definitions. High: control absent or not operating over a material exposure, or a repeat finding not remediated, requiring action within three months. Medium: control weakness that could lead to loss, misreporting or non compliance if not corrected within six months. Low: process improvement."), italic=True)
    t = doc.add_table(rows=1, cols=4); t.style = "Table Grid"
    for i, h in enumerate(["No.", "Workpaper", "Finding", "Rating"]):
        c = t.rows[0].cells[i]; c.text = ""; run(c.paragraphs[0], h, 9, True); shade(c, "D9E2F3")
    for f in d["findings"]:
        r = t.add_row().cells
        for i, v in enumerate([str(f["no"]), f["tab"].split(",")[0], f["title"], f["rating"]]):
            r[i].text = ""; run(r[i].paragraphs[0], v, 9)
    doc.add_page_break()
    h1("3. Detailed findings")
    for f in d["findings"]:
        h2(f"Finding {f['no']}: {f['title']}")
        tb = doc.add_table(rows=0, cols=2); tb.style = "Table Grid"
        for label, content, bold in [("Workpaper", [f["tab"]], False), ("Rating", [f["rating"]], True), ("Observation", f["obs"], False), ("Implication", f["impl"], False), ("Recommendation", f["rec"], False)]:
            cells = tb.add_row().cells
            cells[0].text = ""; run(cells[0].paragraphs[0], label, 9, True); shade(cells[0], "F2F2F2")
            cells[1].text = ""
            for j, para in enumerate(content):
                p = cells[1].paragraphs[0] if j == 0 else cells[1].add_paragraph()
                run(p, para, 9, bold)
        doc.add_paragraph()
    h1("4. Review points for the engagement team (not for management report)")
    run(doc.add_paragraph(), "The following must be cleared before the findings above are issued.")
    t = doc.add_table(rows=1, cols=3); t.style = "Table Grid"
    for i, h in enumerate(["Tab", "Review point", "Action required"]):
        c = t.rows[0].cells[i]; c.text = ""; run(c.paragraphs[0], h, 9, True); shade(c, "D9E2F3")
    for row in d.get("review_points", []):
        r = t.add_row().cells
        for i, v in enumerate(row): r[i].text = ""; run(r[i].paragraphs[0], v, 9)
    sec = doc.sections[0]
    fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(fp, f"{d['client']} | Internal Audit of {d['scope']} | Partner Review", 8, color="808080")
    doc.save(out); print("saved", out)

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
