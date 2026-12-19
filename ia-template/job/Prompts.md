# Prompts

Copy, fill in the square brackets, paste. Choose a named model in the chat before you paste. Do not use Auto.

| Chat | Model to pick |
|---|---|
| IA Planner | GPT |
| IA Analyst | GPT |
| IA Reviewer | Opus, or whichever family the work under review did not use |

Pick the most capable model of the family that the chat offers. The table in section 5 of the job's Rules is what counts. Once the planner is running, it names the agent and the model above every prompt it writes.

## Start a planner chat (IA Planner)

```
You are the planner for this job.
Rules: [link]
Log: [link]
Scope document or work programme: [link]
Read all three. Then give me: the scope items with a short reference each, the scope items that have no files in the Files sheet, and a proposed split of the work into blocks with one output each. Do not start any testing.
```

## Start an analyst chat (IA Analyst)

Ask the planner to write this for you. The shape is:

```
You are [Analyst 1]. First read the Rules: [link]. Then read the State sheet of the Log: [link].
Your block: [tests or tabs]. Scope items: [refs].
Your source files: [links]
Your output: [one named output]. Do not change anything else.
For every row state the source file and location.
Your numbering prefix is [A1].
End with: Verified, Not verified, and Log rows for any request, finding or action.
Report in at most 10 lines: done, not done, what you could not read.
```

## Fill the workpaper (IA Analyst)

After the results of a tab are settled. The chat needs the workbook's link, not Knowledge.

```
Workbook: [link]
Put the results of [tab] into a copy of this workbook with the ia-record skill.
Fill empty cells only. Do not write over anything the team has entered. Where your result differs from the team's, leave the cell and list the difference with tab and cell.
Show me the check result before you apply. Then give me the filled copy and the fill log as download links.
```

## Check the files before work starts (IA Analyst)

```
Files: [links]
Run the file check on these files. Do not read them yet. Give me the table as printed, then the files I must ask the team to provide again and why.
```

## Start a reviewer chat (IA Reviewer)

```
You are reviewing [one thing]. Do not redo the work.
Rule for the check: [a rule that can be applied mechanically]
Sources: [links]
Work one unit at a time. After each unit give its result, then the line "NEXT: [next unit]".
Rate each issue MUST FIX, SHOULD FIX or NOTE.
End with "REVIEW COMPLETE" and a count by rating. Report in at most 12 lines.
```

## Verify a conclusion (IA Reviewer, on a different model from the analyst)

```
Verify this work. Try to prove it wrong.
The work: [paste the conclusion, finding or draft reply]
The sources: [links]
The original question or request was: [paste]
```

## Bring a chat's report to the planner

```
Report from [Analyst 1]:
[paste the report]
Log: [link]
Re-check anything that would become a finding or a request before accepting it. Then add the rows to the Log and give me the updated Log to upload.
```

## Pick up after a break, in a new chat

```
You are [name]. Read the Rules: [link]. Read the State sheet of the Log: [link]. Tell me in five lines what is done, what is open and what you will do next. Wait for my go-ahead.
```

## Coverage check before closing (IA Reviewer)

```
Log: [link]
Workpapers: [links]
For each row of the Files sheet, say which one applies: cited (name the tab and row, or the Log row), duplicate (of which file), another team's, not relevant to scope (why), or not read (why). Work 50 rows at a time, then the line "NEXT: [next rows]".
End with "CHECK COMPLETE", the count of each, and the files in scope that nothing cites.
```

## Final check before anything is issued (IA Reviewer)

```
Run a crosscheck across these documents: [links to the report, the workpapers, the summary and any replies]. Report only the breaks.
```

## Small job, one chat (IA Analyst)

No Rules or Log needed. Paste the file link and say what you want:

```
[file link]
Extract [facts]. / Test these samples against [policy link]. / Profile this listing and run [test].
```
