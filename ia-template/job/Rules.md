# Rules

Every chat reads this file first. Fill in the parts in square brackets, keep the file in the job's folder, and give its link at the start of each chat.

## 1. The job

- Client: [name]
- Subject: [what is being audited]
- Period under review: [from] to [to]
- Log: [link to Log.xlsx]
- Evidence folder: [link]

## 2. Scope

Every test and every request to the client must point to one of these items. If it does not, it is out of scope.

| Ref | Scope item | Source (contract or planning memo clause) |
|---|---|---|
| S1 | [item] | [clause] |
| S2 | [item] | [clause] |

Out of scope: [list]

## 3. Standing decisions

Add to this list as decisions are made. Latest first.

| Date | Decision | Decided by |
|---|---|---|
| [date] | [decision] | [name] |

## 4. Rules for every chat

1. Scope first. Name the scope item for every test and every request. Do not overtest.
2. Follow the job's own work programme. Use its test design and its columns.
3. Knowledge finds and lists files. To read a file in full or run code on it, ask for its link.
4. Use only files of this job. A result from another client or job is not used.
5. Every fact has a source: file and location, with the words quoted.
6. "Not found" lists where you looked. It never becomes "does not exist".
7. Requests to the client are scarce. Check the files already held first. A request states what we have, what is missing, why it is needed, and what follows from each answer.
8. Nothing becomes a finding or a request on one chat's word. The planner re-checks it from the source.
9. "Covered elsewhere" names the file and location, and someone opens it.
10. Every piece of work ends with Verified and Not verified.
11. Anything the team must act on names the file, tab and cell.
12. Do not change the team's master files, the client's request list or another chat's output. Proposals go in your own output. Results for a workpaper go into a copy, filled by the ia-record skill, with its fill log.
13. Rows for the Log are added, never edited. Correct a row by adding a new one that refers to it. Only the planner writes the Log: it adds each chat's rows to a copy and the user uploads it.
14. Use your own numbering prefix.
15. Saved emails are read with code. Code output is shown as printed.
16. Outputs for people are written neutrally and name no tools.
17. A file that cannot be read (password, old format, scanned, damaged) is logged in the Files sheet with the reason. It is never answered from its name.
18. Before the job closes, every file in the Files sheet is cited, a duplicate, another team's, not relevant or not read, and the counts add up.

## 5. Names and numbering

| Chat | Agent | Model to pick in the chat | Block | Prefix |
|---|---|---|---|---|
| Planner | IA Planner | GPT | plan, decisions, re-checks | P |
| Analyst 1 | IA Analyst | GPT | [tabs or tests] | A1 |
| Analyst 2 | IA Analyst | GPT | [tabs or tests] | A2 |
| Reviewer: [subject] | IA Reviewer | Opus | [one check] | R1 |

"GPT" and "Opus" mean the most capable model of that family the chat offers. Pick it by name in the chat before the first message. Never Auto. Change this table if the job uses other models, and keep three things true:
- The planner, and any chat that runs a script, is on the family that runs scripts as shipped: GPT, when last tested. The versions tested and the date are in the README of `ia-template`.
- A reviewer chat is on a different model from the chat whose work it checks.
- A chat stays on one model from start to end. To change model, start a new chat.

## 6. Personal and sensitive data

- Keep identity numbers, bank details and home addresses out of chat replies and out of the Log.
- Refer to people by role in anything for the client.
- Mark any file that holds personal data in the Files sheet.
- [Any client-specific handling rule from the contract]

## 7. Do not touch

- [master workbook name]
- [client request list name]
- [anything else]
