# ia-record — maintainers' notes

Current: **ia-record v1.0**.

- What it does: Write results into a copy of the team's workpaper, with a log of every cell.
- Agent: IA Analyst.
- `scripts/record.py` has four commands: `selftest`, `show`, `check`, `apply`. It needs Python with `openpyxl` and nothing else. It holds no backslash character, so it can be copied into a code sandbox through a viewer that adds them. The selftest checks this.
- Design: empty cells only, a quoted placeholder may be replaced, formulas never. The copy is opened again after saving and every other cell is compared with the original. Items a save cannot keep (embedded files, threaded comments, shapes, EMF or WMF pictures, slicers) stop the run unless the user accepts the loss.
- It works on any workbook, not only one built by `ia-programme`. It does not know the house format and does not restyle anything.
- Release: `python release.py ia-record <version>`, then upload `dist/copilot-ia-record-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
- Not yet proven: a run inside Copilot. Tested outside it on the example work programme and on a workbook with a picture.
