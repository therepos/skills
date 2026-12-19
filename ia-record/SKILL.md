---
name: ia-record
description: Write test results, facts and conclusions into a copy of the team's own workpaper or testing workbook, cell by cell, with a log of every cell written and its source. Use this whenever the user asks to fill in, populate, complete or update a workpaper, testing tab, lead sheet or work programme from results already worked out, asks to "put the results into the workbook", or wants a filled copy to download instead of rows to paste. Not for building a work programme (ia-programme) or updating the RCM and walkthrough sheets (ia-document).
---

# Recording results in the workpaper

The other skills hand back rows. Pasting hundreds of rows by hand is slow and is where errors enter. This skill writes the rows into a copy of the team's workbook with a script, and logs each cell.

Three rules make this safe:
- The workbook you were given is never changed. The script writes a copy.
- Only empty cells are filled. The team's text, formulas, layout and formatting stay as they are.
- The copy is the team's own file with only the filled cells changed. The script writes those cells inside the file and copies every other part as it is, so charts, drop-downs, data bars, comments, shapes, pictures and macros are kept. Nothing is rebuilt.
- Every cell written has a source, and is listed in a log the team reviews.

You decide what goes in which cell. That is judgment. `scripts/record.py` does the writing, the checks and the log. Never write to the workbook with your own code.

## Before you start

- The results must already exist and have passed their own skill: ia-extract, ia-test or ia-analyse, and ia-evaluate for any exception or "no exception". This skill records. It does not test.
- You need the workbook's link pasted in the chat. Knowledge cannot hand the file to the script.
- Run `python scripts/record.py selftest` once per conversation. It must print `SELFTEST PASSED`. If it cannot run, say so and hand back rows instead.

## Step 1: Look at the sheet

`python scripts/record.py show <workbook>` lists the sheets.
`python scripts/record.py show <workbook> <sheet> [first row] [last row]` prints the cells of one sheet with their references.

Read the header rows and find, for each result, the row of the sample and the column of the attribute. Use the sheet's own columns. Do not add columns, rows or sheets. If the sheet has no place for a result, say so and hand that result back as a row.


## Step 2: Write the entries file

One file per sheet, named after the sheet (`A301.json`). One entry per cell.

```json
{
  "by": "A1",
  "entries": [
    {"sheet": "A301", "cell": "H23", "value": "Yes",
     "source": "Award approval.msg, email of 28 Feb 2025 4:12pm",
     "basis": "Approved by the Director, limit S$50,000 (DOA para 4.2)"},
    {"sheet": "A301", "cell": "B34", "value": "5 of 6 samples satisfied. 1 not evidenced (sample 4).",
     "expect": "To be concluded on completion of fieldwork.",
     "source": "Rows 23 to 28 of this sheet"}
  ]
}
```

- `by`: the numbering prefix of this chat.
- `value`: text or a number, in the sheet's own wording (Yes, No, N/A). Not a formula.
- `date`: use this in place of `value` for a date, written as `"date": "2025-03-05"` (year, month, day). It goes in as a real Excel date, so it sorts and calculates. It is shown in the cell's own date format, or as 5 Mar 2025 where the cell has none. A date and time, or a date that is part of a sentence, stays text in `value`.
- `source`: the file and the location in it. Required. An entry with no source is refused.
- `basis`: the fact or the quoted words behind the value. Give it for every No, every Not evidenced and every conclusion.
- `expect`: only for a cell that holds a placeholder such as "TBC" or "Nil". Quote the text now in the cell, exactly. Without it, a filled cell is refused.

What goes in:
- Results that are settled. A result that is Not evidenced is written as that, never as No and never left to look like a pass.
- Where the sheet has a source or reference column, write the source there too, as its own entry.
- Personal data follows the Rules of the job. If identity numbers are not already on the sheet, do not add them.

What never goes in:
- Anything over the team's own work. `expect` is for placeholders only. If the cell holds the team's result and yours differs, leave the cell and report the difference as a review point with the tab and cell.
- A conclusion of "no exception" while any item on the sheet is Not evidenced or not tested.
- Sign-off cells: prepared by, reviewed by, dates of review. Those belong to people.

## Step 3: Check

`python scripts/record.py check <workbook> A301.json [more files]`

Correct every `error:`. Read every `warn:`. A warning about a replaced placeholder means look again at that cell. It must end `CHECK PASSED`.

The script refuses: a cell that is not empty with no matching `expect`, a formula, a cell inside a merged range other than its first cell, the same cell twice, an unknown sheet, a missing source.

## Step 4: Apply

`python scripts/record.py apply <workbook> <output folder> A301.json A302.json ...`

Give a folder, not a file name. The script writes `<name>_filled.xlsx` and `<name>_fill_log.xlsx`. It then compares the copy with the original, part by part: every part of the file other than the filled sheets and the style list must be byte for byte the same, the filled sheets must differ only in the filled cells, and the existing styles must be unchanged. It must print `VERIFY PASSED` and `FILL APPLIED`.

A filled cell keeps the look it would have had: its own format, or the row's or column's. Only the font colour changes. Excel recalculates formulas when the copy is opened, so formulas that use a filled cell show the new result, and Excel may ask to save on closing.

Written cells are in blue font, so the team can see at a glance what came from the script. If the job's Rules name another colour, add `"colour": "<six hex digits>"` beside `"by"`.

Apply all the files of a workbook in one run, against the workbook as the user gave it. Do not apply onto an already filled copy unless the user gave you that copy as the new starting point.

## Step 5: Hand over

Paste the links exactly as the script prints them. Then report:
- cells written, by sheet, and how many replaced a placeholder,
- results you could not place, as rows,
- differences from what the team had already recorded, with tab and cell,
- "Not saved to SharePoint. The filled copy is a download. The team reviews the fill log, then replaces or merges the file."

End with Verified and Not verified. "Verified" here means the script's check of the copy. It does not mean the results are right: that comes from the skills that produced them and from the review.

## When the script stops

- "does not number its rows" or "does not give every cell its reference": the file was written by a program other than Excel. Ask the team to open it in Excel and save it, then run again.
- "protected with a password or old .xls format": ask for a copy saved as .xlsx with no password.
- `VERIFY FAILED`: the copy is deleted. Report what the script printed. Do not hand over a file.

## A long sheet

Work one sheet at a time: show, write its file, check. Apply once at the end. If the chat is cut off, the entries files already written are the progress. If the sandbox does not keep files between turns, print each finished entries file in the chat so it can be created again.

## Output

1. One line: filled or not filled, how many cells, which sheets.
2. The two download links.
3. Rows that could not be placed, and differences from the team's record.
4. Verified and Not verified.
