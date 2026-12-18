# ia-analyse — maintainers' notes

Current: **ia-analyse v1.3**.

- What it does: Run audit tests over a whole listing.
- Agent: IA Analyst.
- `scripts/profile_listing.py` profiles a listing (rows, columns, blanks, date range, totals, duplicate rows, months with no rows) before any test is run. A CSV of 200 MB or more is read in parts. `scripts/match_keys.py` checks the key between two listings before a join: rows, blanks and repeats on each side, keys in both and in one only, as written and cleaned, and the amounts per key. It prints counts, never the keys.
- Release: `python release.py ia-analyse <version>`, then upload `dist/copilot-ia-analyse-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
