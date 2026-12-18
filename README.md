# skills

Skills and agent templates, one folder per skill (`<name>/SKILL.md` plus `scripts/`).

This repository is the source of truth. Update here first, then release and upload again.

```
therepos/skills
│
├── README.md
├── release.py            builds the zips
├── dist                  the built zips for Copilot Agent Builder
│
│   INTERNAL AUDIT (ia)
│
│   Not skills
├── ia-template           masters to copy, nothing here runs live
│   ├── README.md         how to set up the agents
│   ├── agent             paste into Copilot once
│   │   ├── planner.txt
│   │   ├── analyst.txt
│   │   ├── reviewer.txt
│   │   └── tests.xlsx
│   └── job               copy into SharePoint for each job
│       ├── Rules.md      how every chat must behave
│       ├── Log.xlsx      State, Files, Requests, Findings, Actions
│       ├── Prompts.md    how to start each chat
│       └── Setup.md      how to set up a new job
├── ia-lib                READ LIVE by ia-programme and ia-learn, packed into their zips
│
│   Skills of the PLANNER agent
├── ia-programme          build the work programme (AWP)
├── ia-document           update the RCM and walkthrough sheets
├── ia-learn              harvest a finished AWP into the library
├── ia-coordinate         split work across chats, keep the state
│
│   Skills of the ANALYST agent
├── ia-extract            pull facts from documents, with source
├── ia-test               test samples against the client's rule
├── ia-analyse            tests on full listings (DA)
├── ia-evaluate           test other explanations before concluding
├── ia-record             write results into a copy of the workpaper
├── ia-report             write findings and the report
├── ia-followup           follow up prior-year findings
├── ia-respond            reply to reviewer and client queries
│
│   Skills of the REVIEWER agent
├── ia-review             review the team's workpapers
├── ia-verify             try to prove a conclusion wrong
├── ia-crosscheck         report, workpapers and replies agree
│
│   OTHER
├── etcmail               ETC adjustment email
├── zipper                transfer archives
└── distill               end-of-session lessons
```

`ia-evaluate` and `ia-crosscheck` are also uploaded to the Planner, which re-checks before it accepts a finding.

## Names

- The prefix is the domain. `ia-` is internal audit.
- A skill is a verb, or names what it builds: `ia-extract`, `ia-test`, `ia-programme`.
- A folder that is not a skill is a noun: `ia-template`, `ia-lib`.
- A standalone skill outside a domain is one lowercase word: `zipper`, `distill`, `etcmail`.

## What is live and what is not

| Folder | Live or not | What happens when you change it |
|---|---|---|
| `ia-template` | Not live | Nothing, until you paste or copy it again |
| `ia-lib` | Live | Takes effect the next time `ia-programme` and `ia-learn` are released and uploaded |
| `ia-*` skills | Live | Takes effect when the skill is released and uploaded |

## The three agents

| Agent | Role | Skills |
|---|---|---|
| IA Planner | plans and coordinates | ia-programme, ia-document, ia-learn, ia-coordinate, ia-evaluate, ia-crosscheck |
| IA Analyst | does the work and drafts | ia-extract, ia-test, ia-analyse, ia-evaluate, ia-record, ia-report, ia-followup, ia-respond |
| IA Reviewer | reviews and tries to break the work | ia-review, ia-verify, ia-crosscheck |

Set-up steps, tested limits of Copilot and the test workbook are in [`ia-template/README.md`](ia-template/README.md). Setting up a new job is in [`ia-template/job/Setup.md`](ia-template/job/Setup.md).

The line between the two kinds of ia skill:
- `ia-programme`, `ia-document` and `ia-learn` own the AWP workbook. They are one engine (`scripts/awp.py`) that writes the workbook the same way every time. Nothing else writes or restyles it.
- The other ia skills own the thinking. They follow whatever work programme the job has, in its own columns, and hand back rows.
- `ia-record` is the one way those rows reach a workbook. It fills empty cells in a copy of any workbook, never restyles it, and logs every cell. It does not know the house format and does not replace the engine.

## Layout of a skill

```
<name>/
├── SKILL.md        entry point: what the skill does, the commands, the rules (a model reads this first)
├── README.md       maintainers' notes (release steps, design decisions), CHANGELOG.md
├── scripts/        the engine - deterministic work (format, numbering, checks) lives in code, never in the prompt
├── ref/            references the model opens only when a step needs them
└── lib/            (release zip only) data the skill reads; in the repository it may be a shared folder instead
```

Rule of thumb behind every skill here: anything that must stay constant or consistent is code; the model supplies judgement.

## Releases

Users never read this repository; they get a self-contained zip.

- `python release.py <skill> <version>` builds one skill.
- `python release.py all` builds every `ia-*` skill at the newest version in its `CHANGELOG.md`.

Each build writes `dist/skill-<name>-<version>.zip` (one folder named after the skill) and `dist/copilot-<name>-<version>.zip` for Microsoft 365 Copilot Agent Builder's "Upload skill": the same files with `SKILL.md` at the zip root, no directory entries and no Unix attributes, because Agent Builder rejects zips that have them. In the zip, the description in `SKILL.md` starts with the version (`v2.4 - Build ...`), so a skills list shows which release is installed.

Only the `copilot-` zips are kept in `dist`.

## History

The work-programme skills were first released as `awp-generate`, `awp-update` and `awp-learn`, with `awp-lib` and `awp-agent`. They were renamed on 18 December 2026 so that the prefix names the domain. Workbooks built before the rename still pass `verify`. The commands keep their names (`/awp-build`, `/awp-template`, `/awp-release`) and the engine file is still `awp.py`, since AWP is what the workbook is called.

## Other skills

| Folder | Role |
|---|---|
| `zipper/` | unzip or zip the user's password-protected transfer archives |
| `distill/` | end of a session: consolidate its lessons into the project's instruction file (targeted edits, no appending; respects `Updates: only via /<command>`) |
| `etcmail/` | ETC Projection screenshots → the "[For Approval] ETC Adjustment" email to the partner as an Outlook draft (Copilot agent skill; each user's partner and CC go in their agent's instructions) |
