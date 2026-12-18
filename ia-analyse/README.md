# ia-analyse — maintainers' notes

Current: **ia-analyse v1.1**.

- What it does: Run audit tests over a whole listing.
- Agent: IA Analyst.
- `scripts/profile_listing.py` profiles a listing (rows, columns, blanks, date range, totals, duplicate rows, months with no rows) before any test is run.
- Release: `python release.py ia-analyse <version>`, then upload `dist/copilot-ia-analyse-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
