# ia-crosscheck — maintainers' notes

Current: **ia-crosscheck v1.0**.

- What it does: Check that the report, workpapers, summaries and replies agree with each other.
- Agent: IA Reviewer and IA Planner.
- No script. Uploaded to two agents.
- Release: `python release.py ia-crosscheck <version>`, then upload `dist/copilot-ia-crosscheck-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
