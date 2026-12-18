# ia-respond — maintainers' notes

Current: **ia-respond v1.0**.

- What it does: Draft replies to reviewer and client queries that agree with the workpaper.
- Agent: IA Analyst.
- No script. Runs ia-evaluate when a query questions a conclusion.
- Release: `python release.py ia-respond <version>`, then upload `dist/copilot-ia-respond-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
