# ia-followup — maintainers' notes

Current: **ia-followup v1.0**.

- What it does: Follow up prior-year findings.
- Agent: IA Analyst.
- Carried over from the earlier follow-up review skill.
- Release: `python release.py ia-followup <version>`, then upload `dist/copilot-ia-followup-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
