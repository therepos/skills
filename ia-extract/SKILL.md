---
name: ia-extract
description: Pull facts out of audit evidence (policies, contracts, approval papers, emails, quotations, invoices, system listings, minutes, screenshots, workpapers) into a sourced table. Use this whenever the user asks what a document says, asks to find, list, extract or look up dates, amounts, approvers, clauses, thresholds or terms, asks whether something is in the files, or needs facts gathered before a test or a write-up. Also use it when the user says a file was missed or asks where something came from.
---

# Evidence extraction

The purpose is a table of facts that someone else can check in seconds. Each fact is tied to the exact place it came from. Nothing in the table is a judgment.

Two things go wrong most often. A fact is taken from a search snippet or a summary and the full document says something different. Or a fact is not found and is reported as not existing. The steps below prevent both.

## Step 1: Fix the scope

State in one line what is being extracted, from which files, for which period. If the user named no files, list the files you intend to read and why, then proceed.

Work on one file at a time. Use your knowledge sources to find and list the files of this job. To read a file in full or run code on it, you need its link pasted into the chat, so ask for the link by file name and path. A search result is a pointer to a file, not a reading of it. Do not answer from search results, and do not use a file that sits outside this job's folder.

## Step 2: Read the file itself, all of it

- Check first. Run `scripts/can_read.py` once per conversation with no file, to see what this sandbox can open. Then run `scripts/can_read.py <file> [more files]` on the files you were given. It tells the type from the file's own content and gives one verdict per file: CAN READ, CAN READ WITH LIMITS or CANNOT READ, with the reason (a password, an old format, a scanned PDF, a cut-off file, embedded files inside a workbook). Every file that is not CAN READ goes in the reading log with that reason, and the user is told what to provide instead. Never work around a file you cannot read by answering from its name or from a search result.
- Open the file. Do not rely on search results, previews, file names or an earlier summary.
- Long document: read it in parts until the end. Note the page count.
- Spreadsheet: read every sheet, including hidden ones. Note the sheet names and row counts. Evidence is often in pictures placed on the sheet. Run `scripts/extract_workbook.py <file.xlsx> <output folder>` to list every cell and every picture, then look at the pictures.
- Email saved as a file (.msg): always run `scripts/read_msg.py <file.msg> <hours ahead of UTC>`. Plain reading misses the sender and the sent time, and those are usually the facts the audit needs. Take the sender, recipients and sent time from the script's output only. If it prints NOT IN FILE, report NOT IN FILE. Never build an email address from a name or from the pattern of other addresses. Then read the whole chain, oldest first, and open each attachment. The last message is not the whole story.
- Code output is shown exactly as printed. Do not retype it, tidy it or fill a gap in it.
- Scanned page or picture: read it if you can. If the text is unclear, say so and do not guess.
- Listing or data file: use the ia-analyse skill for anything that involves counting or matching.

Keep a reading log as you go:

| File | Read | Could not read |
|---|---|---|
| name | pages 1 to 14, or sheets A, B (240 rows) | page 9 scanned and unclear, 2 attachments not opened |

A file with a password, in an old format or damaged is a row in this log, not a silent gap. Say which facts wanted could be in it.

## Step 3: Record each fact with its quote

One row per fact. Copy the words first, then give the value.

| No | Fact wanted | Value | Quote (exact words) | File | Location | Type |
|---|---|---|---|---|---|---|
| 1 | Approval date of the award | 28 Feb 2025 | "Approved. 28/2/2025" | Award approval.msg | email of 28 Feb 2025, 4:12pm | SEEN |

Rules:
- The quote is exact, including odd spelling. Keep it short, a sentence or less.
- Location is a page number, a sheet and cell, a clause number, or an email date and time.
- Type is SEEN (in the document), TOLD (someone's statement, say who and when), or WORKED OUT (your calculation, show it).
- Dates as written in the document, then in full if the format is unclear. 03/04/2025 is ambiguous. Say which reading you took and why.
- Amounts with currency, and whether tax is included, as the document states.
- Names of people as written. In anything meant for the client, use the role.
- If a document states a fact twice and the two differ, record both rows and mark them CONFLICT.
- If two documents differ, record both. Do not choose between them.

## Step 4: Deal with what was not found

For each fact wanted and not found, add a row:

| No | Fact wanted | Value | Where looked |
|---|---|---|---|
| 7 | Contractor's insurance certificate | NOT FOUND | Contract (all 42 pages), award email chain (6 emails), payment file (3 invoices) |

Then ask where else it could be, and say so: another folder, an attachment that was not opened, a picture inside a workbook, a different version of the file, a document the team holds outside the shared folder.

Never turn NOT FOUND into "there is no", "was not obtained" or "was not performed". Those are conclusions about the client. They go through the ia-evaluate skill.

## Step 5: Check your own table

Before giving the table:
- Re-open the source for every row that carries a date, an amount, a name or a clause number, and confirm the quote.
- Check that each value follows from its quote and from nothing else.
- Check that nothing in the table came from memory or from a different engagement.
- Count the rows against the list of facts wanted. Every fact wanted is either a row with a quote or a NOT FOUND row.

## Output

1. One line: what was extracted, from how many files.
2. The fact table.
3. The NOT FOUND rows, with where you looked and where else it could be.
4. The reading log, limited to files with something you could not read.

No commentary on what the facts mean unless the user asked for it.
