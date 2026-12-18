# ia-report — maintainers' notes

Current: **ia-report v1.0**.

- What it does: Write findings and the report.
- Agent: IA Analyst.
- Carried over from the earlier report writing skill. `scripts/build_report.py` is unchanged.
- Release: `python release.py ia-report <version>`, then upload `dist/copilot-ia-report-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
