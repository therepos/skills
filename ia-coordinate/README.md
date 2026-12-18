# ia-coordinate — maintainers' notes

Current: **ia-coordinate v1.0**.

- What it does: Split a job across chats, write their prompts, keep the state, consolidate from the Log.
- Agent: IA Planner.
- No script. Works with `ia-template/job` (Rules.md and Log.xlsx).
- Release: `python release.py ia-coordinate <version>`, then upload `dist/copilot-ia-coordinate-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
