# ia-record — maintainers' notes

Current: **ia-record v1.2**.

- What it does: Write results into a copy of the team's workpaper, with a log of every cell.
- Agent: IA Analyst.
- `scripts/record.py` has four commands: `selftest`, `show`, `check`, `apply`. It needs Python with `openpyxl` and nothing else. It holds no backslash character, so it can be copied into a code sandbox through a viewer that adds them. The selftest checks this.
- Design: empty cells only, a quoted placeholder may be replaced, formulas never.
- Writing: the script does not save the workbook through openpyxl, because a library save rebuilds the file and drops what it does not understand (charts, newer drop-downs and data bars, shapes, threaded comments, slicers). It copies the file part by part and edits only the XML of the filled cells: text goes in as an inline string, so the shared string list is not touched; the blue font is a new font and a new cell style added at the end of the style lists, copied from the cell's own style (or its row's or column's), so no existing style changes; the workbook part gets `fullCalcOnLoad` so Excel recalculates. openpyxl is used only to read.
- Check: after writing, every untouched part is compared byte for byte, the filled sheets are compared with the filled cells taken out, the style lists must start with the original entries, and the filled cells are read back for value and colour.
- It works on any workbook, not only one built by `ia-programme`. It does not know the house format and does not restyle anything.
- Release: `python release.py ia-record <version>`, then upload `dist/copilot-ia-record-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
- Not yet proven: a run inside Copilot, and opening a filled copy in Excel itself. Tested outside Copilot on 19 December: the selftest (a chart, a drop-down from another sheet, data bars and a note all kept), the example work programme (still passes `awp.py verify`), and copies of two real team workbooks of 196 and 77 parts with pictures and notes. Both copies passed the script's own check, showed no new errors against the spreadsheet schema, and opened in LibreOffice with the same formula results as the originals.
