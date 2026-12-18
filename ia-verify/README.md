# ia-verify — maintainers' notes

Current: **ia-verify v1.0**.

- What it does: Try to prove a piece of work wrong from its sources.
- Agent: IA Reviewer.
- No script. Run on a different named model from the one that produced the work.
- Release: `python release.py ia-verify <version>`, then upload `dist/copilot-ia-verify-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
