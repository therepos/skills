# ia-test — maintainers' notes

Current: **ia-test v1.2**.

- What it does: Test samples against the client's own rule.
- Agent: IA Analyst.
- No script. The skill follows the job's own work programme where one exists and never restyles the team's workbook.
- Release: `python release.py ia-test <version>`, then upload `dist/copilot-ia-test-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
