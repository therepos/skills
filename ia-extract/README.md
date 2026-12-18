# ia-extract — maintainers' notes

Current: **ia-extract v1.2**.

- What it does: Pull facts out of evidence into a sourced table.
- Agent: IA Analyst.
- `scripts/read_msg.py` reads the sender, recipients and sent time of a saved email from the file's own properties, because plain reading in Copilot misses them. `scripts/extract_workbook.py` lists every cell and picture of a workbook. `scripts/can_read.py` prints what the sandbox can open and, for each file, its real type and whether it can be read (password, old format, scanned PDF, damaged, embedded files).
- Release: `python release.py ia-extract <version>`, then upload `dist/copilot-ia-extract-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
