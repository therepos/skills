# ia-evaluate — maintainers' notes

Current: **ia-evaluate v1.0**.

- What it does: Before anything is called an exception, a finding, "no exception" or a client question: list the other explanations, test them on every case, classify.
- Agent: IA Analyst and IA Planner.
- No script. This is the step that stops a correct number being given a wrong story. Uploaded to two agents.
- Release: `python release.py ia-evaluate <version>`, then upload `dist/copilot-ia-evaluate-<version>.zip` under the agent's Skills. Add a row to `CHANGELOG.md` first.
- The description in `SKILL.md` is what Copilot uses to decide when to load the skill. Keep it specific. The body must stay under 20,000 characters.
