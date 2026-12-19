# ia-template — masters to copy

Nothing in this folder runs live. It holds the text you paste into Copilot once, and the files you copy for each job. If you change something here, the live copies do not change until you paste or copy again.

```
ia-template
├── agent             paste into Copilot once
│   ├── planner.txt   instructions of IA Planner
│   ├── analyst.txt   instructions of IA Analyst
│   ├── reviewer.txt  instructions of IA Reviewer
│   └── tests.xlsx    test cases and scorecard
└── job               copy into SharePoint for each job
    ├── Rules.md      how every chat must behave
    ├── Log.xlsx      State, Files, Requests, Findings, Actions
    ├── Prompts.md    how to start each chat
    └── Setup.md      how to set up a new job
```

## The three agents

| Agent | What it does | Instructions | Skills to upload (newest `dist/copilot-<skill>-<version>.zip` of each) |
|---|---|---|---|
| `IA Planner` | Builds the work programme. Coordinates a job across chats. | `agent/planner.txt` | ia-programme, ia-document, ia-learn, ia-coordinate, ia-evaluate, ia-crosscheck |
| `IA Analyst` | Gathers evidence, tests, analyses, records results in a copy of the workpaper, drafts findings and replies. | `agent/analyst.txt` | ia-extract, ia-test, ia-analyse, ia-evaluate, ia-record, ia-report, ia-followup, ia-respond |
| `IA Reviewer` | Reviews workpapers. Tries to prove the work wrong. | `agent/reviewer.txt` | ia-review, ia-verify, ia-crosscheck |

Descriptions for the agent screen. Each starts with the model to pick in the chat, because the description is shown whenever the agent is opened. The Planner needs GPT. The analyst and the reviewer must be on different models. Which way round is better is not yet proven:
- IA Planner: `Use GPT. Builds and updates the internal audit work programme, and coordinates a job worked through several chats.`
- IA Analyst: `Use GPT. Extracts facts from audit evidence, tests and analyses it, and drafts findings with the source stated for every claim.`
- IA Reviewer: `Use Opus. Give it a piece of work and its sources, and it tries to prove the work wrong before the client or the reviewer does.`

## Set up an agent

1. Copilot → Agents → Create agent → Configure. Enter the name and description.
2. Paste the whole instructions file into **Instructions**.
3. **Skills → Add → Upload skill**: upload each zip as it is. Do not unzip. The list then shows each skill with its version at the start of the description (`v1.0 - Pull facts ...`).
4. Set the thinking level to **Think deeper**. The agent screen offers no named model.
5. Knowledge: add the folder of each open job, and remove it when the job closes (see `job/Setup.md`). Agent Builder has no copy option, so there are no per-job copies.
6. Save. Keep the agent private until it has passed the tests.
7. For IA Planner, in **Preview** ask: `run the selftest of each skill`. Expect four lines starting `SELFTEST PASSED` (ia-programme, ia-document, ia-learn, ia-coordinate), with the same versions as the zips. If a selftest cannot run, the chat has no script sandbox: try another model in the model picker, in a new chat. The skills need Python with `openpyxl`, and the sandbox cannot install packages.

In the chat, choose a named model each time. Use one model for the analyst and a different one for the reviewer, so the review is independent.

## What Copilot can and cannot do

Tested in Copilot Chat, in a bare Agent Builder agent and in IA Analyst on 18 December 2026, with GPT-6.2 Sol and Opus 5.5. This table is the only place that names versions. Everywhere else, "GPT" and "Opus" mean the most capable model of that family the chat offers. When a new version arrives, run the short tests again and update the date and versions here.

| Capability | Result | What the agents do about it |
|---|---|---|
| Read a file from a link pasted in the chat, and run code on it | Works. Exact on a 63 MB workbook with both named models | Files are read in full from links |
| List the files of a folder set as Knowledge | Works. 27 of 27 files with paths | Knowledge is used to find and list |
| List a folder in plain chat, with no Knowledge | Does not work. Search only, 8 of 27 | Add the job folder to the agent's Knowledge, or use the script in `job/Setup.md` |
| Run code on a file reached through Knowledge alone | Does not work. The code area cannot fetch the file | Ask the user for the link |
| Say "not found" when a document is not there | Works. It said so and said where it looked | Required by the instructions |
| Save or add to a file in SharePoint | Does not work | The chat hands back a file to upload. The planner adds every chat's rows to a copy of `Log.xlsx` (`ia-coordinate`), and `ia-record` fills a copy of the workpaper |
| Sender and sent time of a saved email by plain reading | Unreliable. Three settings gave three answers, one with an address that is not in the file | `ia-extract` reads emails with a script |
| Stay inside the Knowledge folder | Not strictly. It searched the whole site | Instructions say to use only files of the job |
| Find a file through Knowledge, then read it from its link | Works. IA Analyst found the right saved email in the job folder without a link, asked for the link, then read the sender and sent time with the script | The usual flow of every job |
| Copy an agent | Not offered. The menu has only a download for Teams and a move to Copilot Studio | Same three agents for every job. Knowledge changes |
| Upload the skill zips to an agent | Works. Seven zips accepted for IA Analyst | Upload each zip as it is |
| Run a skill's script, GPT model | Works. The script is in the code area and ran as shipped. The three Planner selftests passed with the versions of the zips | Run it as it is |
| Run a skill's script, Opus model | Not directly. The code area cannot see the skill folder. The view tool can open the script but adds backslashes | The agent copies the script into the code area. Analyst and reviewer scripts hold no backslash, so every one it sees is removed. Planner scripts are too long to copy. On Opus the Planner refused to build and asked for the zips, which is the right behaviour: use GPT-6.2 Sol for the Planner |
| Data test over a full listing | Profile exact. First duplicate test wrongly reported nil because it matched on a joined column. After `ia-analyse` 1.1 it found all three matching pairs, but added an invoice total over its lines and missed a credit that cancelled one pair | `ia-analyse` 1.2: read values before matching, prove a nil result, sort the flags, count a repeated document total once, search for cancelling entries by invoice number |
| Review by a second agent on the other model | Works. IA Reviewer on GPT-6.2 Sol caught the overstated amount in the analyst's result and noted that a recorded refund is not proof of cash received | Analyst on one named model, reviewer on the other |

## Updating

- A new skill release: delete that skill in each agent that has it, upload the new zip. A skill without a version in front of its description is an old upload.
- A change to an instructions file: edit it here, then paste it again in the agent. `release.py` copies `agent/planner.txt` into the three work-programme zips as `ref/agent-instructions.txt`, so those zips carry the instructions they were released with.
- A change to a job template: new jobs get it. Running jobs keep their own copy.

## Testing the agents

Use `agent/tests.xlsx`. Fill each case from a closed job that already sits in SharePoint, with the signed-off workpaper as the right answer. Run every case on both named models. The scorecard gives the pass rate and the failure mode that causes most misses. Repeat after any change to the instructions or a skill, and when Microsoft changes the models.

## The six failure modes

The instructions, the review skills and the tests are all built around the same six.

| No | Failure mode | What it looks like |
|---|---|---|
| 1 | First answer | Takes the first explanation that fits. Does not test others. |
| 2 | Absence | "I did not find it" becomes "it does not exist". |
| 3 | No source | States something with no document and location behind it. |
| 4 | Wrong question | Answers a different question, period, population or unit. |
| 5 | Overstatement | Wording claims more than the work supports. |
| 6 | Padding | Writes to look thorough, not to be used. |

## What has not been proven

- Whether Copilot always picks the right skill. In the tests on 18 December it did. If it does not, name the skill in the request.
- `agent/tests.xlsx` has not been run on a closed job.
- `ia-record` (fill a copy of the workpaper), `log.py` (add rows to a copy of the Log), `can_read.py` (file check) and `match_keys.py` (two-file key check) were written and tested outside Copilot on 18 December. None has been run inside Copilot. First test: the selftest of `ia-record` in IA Analyst on each model, then a fill of one tab of a closed job, compared cell by cell with the signed-off tab.
- Whether uploading the updated Log over the old one in SharePoint keeps the link every chat was given. It should, since the file name is the same. Check once.
- IA Analyst now has eight skills, the most an agent takes. A ninth means moving one to another agent.
- Whether an agent can open a file from a link it reads inside the Files sheet of the Log, without the link being pasted in the chat. If it can, the user pastes one link per job. If it cannot, the user pastes the links of each block. Test this before a job with hundreds of files.
- A CSV of 200 MB or more, a workbook with a password, and a scanned PDF. The largest file tested in Copilot is a 63 MB workbook. Which Python modules the code area has is not known: `can_read.py` with no file prints the list. Run it once on each model and record the result in the table above.
- The file-list script in `job/Setup.md` has not been run on the laptop.
- Which model is the better analyst and which the better reviewer. Both pairings worked once each.
