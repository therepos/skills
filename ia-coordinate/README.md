# ia-coordinate — maintainers' notes

Current: **ia-coordinate v1.3**.

- What it does: Split a job across chats, write their prompts, keep the state, consolidate from the Log.
- Agent: IA Planner.
- `scripts/log.py` (`selftest`, `show`, `check`, `add`) adds rows to a copy of `Log.xlsx`. It finds each table by its header row and reads the accepted values from the sheet's own drop-down lists, so the template can gain columns without a change to the script. `VERSION` in the script follows the skill version. Works with `ia-template/job` (Rules.md and Log.xlsx).
- Release: `python release.py ia-coordinate <version>`, then upload `dist/copilot-ia-coordinate-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
