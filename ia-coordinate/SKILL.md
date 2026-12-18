---
name: ia-coordinate
description: Organise an audit job that is worked through several chats at once, with one person carrying messages between them. Use this whenever the user wants to plan or split the work, set up a new job, write prompts for analyst or reviewer chats, decide what to do next, update the state of the job, take in a chat's report, measure progress, or build a consolidated output such as a findings list, a request list or a status pack from the Log.
---

# ia-coordinate

Several chats can do in a day what one cannot, but only if they do not collide and nothing is lost between them. Chats do not see each other. What holds the work together is a small set of shared files and a few rules that every chat follows. The planner's job is to keep those in order and to keep judgment in one place.

## The shared files

Both come from `ia-template/job` and sit in a folder the user controls.

1. `Rules.md`. A short file every chat reads first: scope, standing decisions, names, what not to touch.
2. `Log.xlsx`. One workbook the user keeps, with these sheets:
   - State: what is decided and what is open, newest first.
   - Files: every evidence file with its link.
   - Requests: questions or requests to the client.
   - Findings: candidate findings.
   - Actions: things a person on the team must do.

The chats cannot save to SharePoint, so the Log has one writer: the planner. Analyst and reviewer chats end their reply with their rows. The user pastes each report into the planner chat, and the planner adds the accepted rows to a copy of the Log with `scripts/log.py` and hands the copy back (see "Updating the Log"). The user uploads it over the Log. Nobody pastes rows into cells, and two chats can never overwrite each other's rows. Rows are only ever added. A row is corrected by adding a new row that refers to the old number.

Each chat hands back one output of its own and nothing else. Where the output is the team's workpaper, the analyst fills a copy with the ia-record skill and hands back the filled copy and its fill log. The master stays with the team.

## Step 1: Set up

- Scope. If the job has a work programme with a Scope sheet, take the scope items from it. Otherwise read the scope document and list the items. Give each a short reference. Every later test and request points to one of these.
- Files. Read the Files sheet. Map files to scope items. List scope items with no files, and files that map to nothing.
- Links. A chat can read a file in full only from its link. Put the link of every file in the Files sheet at the start (the script in `Setup.md` does this in one go), and give each analyst the links of its block in its prompt. A job with hundreds of files cannot be run by pasting links one at a time.
- Unreadable files. Have an analyst run the file check of ia-extract (`can_read.py`) over the files of its block first. Anything with a password, in an old format or damaged becomes an Action for the team on day one, not a surprise at the end.
- Rules. Fill in `Rules.md` with the scope items and the user's standing decisions.
- Layout. Mock the layout of each output in chat and agree it before any file is built.

## Step 2: Split the work

- Divide the work into blocks that do not overlap. A block is a set of tests or workpaper tabs with its own source files and its own output.
- No two chats write to the same output. No chat edits the team's master file, the client's request list or another chat's output.
- Give each chat a name and a numbering prefix so two chats never use the same number. The planner is P. Analyst chats are A1, A2 and so on. Reviewer chats are R1, R2 and so on. Rows from analyst 3 are numbered A3-01, A3-02.
- Put mechanical work (extraction, counting, matching, coverage checks) in analyst chats. Keep judgment (is this a finding, is this request needed, what does it mean) with the planner.
- Every chat has a named model, taken from the table in section 5 of the Rules. Analyst chats and reviewer chats run on different named models, so a review is independent of the work. The planner and any chat that runs a script use the model the Rules give for scripts. If the Rules name no models, ask the user once which named models they can pick, and have the table filled in before writing prompts.

## Step 3: Write the prompts

Label every prompt with its destination. A prompt pasted into the wrong chat, or into the right chat on the wrong model, wastes a round. Above each code block put one line, outside the block:

    For Analyst 1 | agent: IA Analyst | model: <named model from the Rules> | new chat

Say "new chat" or "the existing chat". Never write "Auto", "the default" or "any model".

Analyst prompt:

    For <chat name>
    You are <chat name>. First read the Rules: <link>. Then read the State sheet of the Log: <link>.
    Your block: <tests or tabs>. Scope items: <references>.
    Your source files: <links>.
    Your output: <one named output>. Do not change anything else.
    For every row state the source file and location.
    Your numbering prefix is <prefix>.
    End with: Verified, Not verified, and Log rows for any request, finding or action.
    Report in at most 10 lines: done, not done, what you could not read.

Reviewer prompt:

    For <chat name>
    You are reviewing <one thing>. Do not redo the work.
    Rule for the check: <a rule that can be applied mechanically>.
    Sources: <links>.
    Work one unit at a time. After each unit give its result, then the line "NEXT: <next unit>".
    Rate each issue MUST FIX, SHOULD FIX or NOTE.
    End with "REVIEW COMPLETE" and a count by rating. Report in at most 12 lines.

A review brief is narrow and mechanical. "Check the workpaper" is not a brief. "For each of the 17 tabs, does every Yes or No have a source file and location beside it" is.

## Step 4: Take in a report

When the user pastes a chat's report:

1. Check it against its block. Was everything in the block addressed? What was left?
2. Read the Verified and Not verified lines. Anything not verified stays open.
3. For each proposed finding or client request, re-perform the key point from the source yourself, then run the ia-evaluate skill. Accept, send back, or drop. Analysts count well. The question "is there another explanation, and can the evidence rule it out" stays with the planner.
4. For each "covered elsewhere", open the place named. If no place is named, it is not covered.
5. Add the result to the Log (next section): the accepted rows with their re-check result, a State entry for what was accepted, sent back or dropped, and the three summary lines.

If a chat's result shows an earlier planner position was wrong, record a Correction in the State sheet. Do not quietly change course.

## Updating the Log

Run `python scripts/log.py selftest` once per conversation. It must print `SELFTEST PASSED`. If it cannot run, hand back the rows as text and say that they must be pasted.

1. You need the Log's link pasted in the chat. `python scripts/log.py show <Log.xlsx>` prints each sheet's columns, the values a column accepts, the highest number each chat has used and the state.
2. Write one rows file per report taken in, named after the chat (`A1.json`):

```json
{
  "by": "P",
  "rows": [
    {"sheet": "Requests", "No": "A1-03", "Logged by": "A1", "Scope ref": "S2",
     "What we already have": "...", "What is missing or what was found": "...",
     "Why we need it": "...", "Verified": "...", "Not verified": "...",
     "Planner re-check": "Accepted"},
    {"sheet": "State", "Type": "Decision", "What was decided or changed": "A1-03 accepted after re-check",
     "Why": "...", "What it affects": "Request list"}
  ],
  "updates": [
    {"sheet": "Requests", "No": "A1-01", "Status": "Sent", "Note": "sent 19 Dec"}
  ],
  "summary": {"done": "...", "open": "...", "do_not_touch": "..."}
}
```

   - A row's keys are the column headers exactly as `show` prints them. The number keeps the prefix of the chat that raised it. The date and the opening status are filled in if left out.
   - `updates` changes only the re-check, status and note of a row already in the Log. Anything else is corrected with a new row.
   - `summary` replaces the three lines at the top of the State sheet. Write them for a newcomer.
   - A row the re-check sent back or dropped is still logged, with that result. The Log shows what was raised, not only what survived.
3. `python scripts/log.py check <Log.xlsx> A1.json A2.json`. Correct every `error:`. The script refuses a number already in the Log or used twice, a number that does not match its chat, an empty required column, a value a column does not accept, and anything that looks like an identity number.
4. `python scripts/log.py add <Log.xlsx> <output folder> A1.json A2.json`. It writes a copy under the same file name, puts new State entries on top, and confirms every row that was in the Log is still there. It must print `VERIFY PASSED` and `LOG UPDATED`.
5. Paste the link as printed. Tell the user to upload the file to the job folder and choose Replace, and say when you read the Log: a change made in SharePoint after that is not in the copy.

Take in several reports in one run where you can. One upload then covers all of them.

## Step 5: Requests to the client

Before a request is accepted into the Log, it has:
- the scope item it serves,
- what we already have,
- what is missing or what was found,
- why it is needed,
- what follows if the answer is one thing or the other,
- verified and not verified.

Then ask: can the files held answer it, and would the conclusion change either way? If not, drop it. Fewer, well-founded requests are worth more than a long list.

## Step 6: Measure progress

Do not estimate. The planner and the analysts are the authors and will overstate.

- Define the unit: a test step, a tab, a sample, a request item.
- Count units listed and units done with evidence. A unit is done only when its output has a source for every row and nothing is left as "to follow".
- Have a separate reviewer chat do the count with that rule.
- Report "N of M" and list what is not done. A percentage alone is not a report.

## Step 7: Coverage before closing

"We covered everything the client provided" is a claim. Prove it from the Files sheet before the last request list or the report goes out.

- Every row of the Files sheet ends in exactly one of: cited (a workpaper row or a Log row names it), duplicate of another file (name the other file and how you know: same size, or compared), another team's (say whose), not relevant to scope (say why in a few words), could not be read (say why).
- The counts add up to the number of files. Give the count of each.
- A file that is in scope and not cited is opened by an analyst before the job closes. Uncited is not the same as irrelevant.
- Compare the file list with the list at the start. Files added since are new evidence. Files changed since are flagged: an evidence copy should not change.
- Give this to a reviewer chat as a mechanical brief: "For each row of the Files sheet, which of the five applies, and where is it cited."

## Step 8: Consolidate

- Build each consolidated output from the Log sheets, not from what the chats said.
- Keep the row numbers so every line can be traced back.
- Mark what changed since the previous issue.
- Run the ia-crosscheck skill before the output goes to the team or the client.
- Outputs for people are written neutrally and name no tools.

## Keeping the state

The State sheet is what lets a chat be closed and a new one continue. After every decision, add a State row through `log.py`: date and time, what was decided or changed, why, and what it affects. The top of the sheet always answers three questions for a newcomer: what is done, what is open, what must not be touched.

## Output

First line: the answer or the outcome.

Then, as the task requires:
- prompts in code blocks, each headed with its destination,
- the updated Log as a download link, as the script prints it (or, if the script cannot run, "Log rows", tab-separated, in the column order of the sheet they belong to),
- at most five bullets for what the user must decide or act on.

Last, whenever the user has something to carry or do, end with "Do next": numbered steps in the order to do them, one action each. Name the chat, the file and the place. The user is running several chats and should never have to work out the order.

```
Do next
1. Upload Log.xlsx to the job folder and choose Replace.
2. Open a new IA Analyst chat. Pick <analyst model>. Paste "For Analyst 1".
3. Open a new IA Reviewer chat. Pick <reviewer model>. Paste "For Reviewer 1".
4. When each one ends with its report, paste the whole reply here with the Log's link.
Waiting on: Analyst 2 (tests 4 to 6).
```

- A step that opens a chat names the agent and the model to pick, by name. A step in an existing chat names the chat only.
- A step that can run at the same time as another says so. A step that must wait says what it waits for.
- "Waiting on" lists every chat that has not reported, so nothing is forgotten when the user comes back.
- If nothing is needed from the user, say "Nothing for you to do until [event]".
