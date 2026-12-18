# ia-review — maintainers' notes

Current: **ia-review v1.0**.

- What it does: Review the team's workpapers for reportable findings and file quality.
- Agent: IA Reviewer.
- Carried over from the earlier workpaper review skill. `scripts/extract_workbook.py` and `scripts/build_memo.py` are unchanged.
- Release: `python release.py ia-review <version>`, then upload `dist/copilot-ia-review-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
