---
name: ia-test
description: Test a sample of transactions, contracts, access rights, approvals or other items against the client's own rule and record the result in a testing table. Use this whenever the user asks to test samples, perform control testing or a walkthrough test, check items against a policy, procedure, delegation of authority, contract clause or regulation, fill in a testing tab or lead sheet, or check whether a control operated. Also use it to check a test the team has already done.
---

# Sample testing

A sample test answers one question: for each item, did the client do what its own rule required at the time? The value of the test depends on three things that are decided before any item is opened: the rule, the attributes and the population. Most weak tests fail on one of these, not on the ticking.

## Step 0: Follow the engagement's own work programme

Before designing anything, look for the test in the engagement's work programme or testing workpaper.

- If a test sheet exists, it is the design. Use its control, its attributes, its sample and its columns. Record results in those columns, in the same order, so the team can paste them straight in.
- Look at the pictures on the test sheet before testing. Teams paste screenshots beside the rows as evidence, and the client's rule (an approval limit, a signing matrix) is often a picture too. Reading cells alone misses them. Run `extract_workbook.py` from the ia-extract skill on the workbook: it lists each picture with its sheet and the cell it sits on. View every picture on the test sheet and note which sample row each one belongs to.
- If the sheet's design has a gap (an attribute that does not cover the rule, a sample that does not fit the test), say so as a review point. Do not quietly redesign the test.
- If no programme exists for this test, build the test from the client's rule using the steps below, and say that you did.
- Never restyle, renumber or rebuild the team's workbook. Hand back rows. If the user wants the results in the workbook, use the ia-record skill: it fills empty cells in a copy and logs each one.

## Step 1: Pin down the rule

- Find the rule in the client's own document: policy, procedure, delegation of authority, contract, regulation. Quote the clause with its number.
- Check the version. The rule must have been in force on the date of each item tested. Note the effective date.
- If no written rule exists, say so. The test then becomes a design question, not a compliance test. Do not invent a rule from good practice and test against it as if the client had set it.
- If the client's practice differs from the written rule and has been approved or consistently applied, note it. That may be an alignment point, not a failure.

## Step 2: Turn the rule into attributes

Write each requirement as a question that can be answered Yes, No or Not applicable from a document.

| Ref | Attribute | Clause | Evidence that answers it |
|---|---|---|---|
| A | Was approval given by the authority required for this value? | DOA para 4.2 | approval email or system record |
| B | Was approval dated before the commitment? | Procedure 3.1 | approval date against order date |

- One requirement per attribute. "Approved and on time" is two attributes.
- State how thresholds apply: with or without tax, per item or cumulative, at or above.
- Not applicable needs a reason for each item, taken from the facts of that item.

## Step 3: Check the population and the sample

- State the population: source listing, period, row count and total. Agree it to a control total if one exists.
- Say how the sample was chosen and by whom. A sample chosen by the client is not independent.
- Check the sample fits the test. A test of purchases above a threshold needs samples above it.
- Note any part of the population the sample cannot speak for.

## Step 4: Test each item from its documents

For each item and each attribute:
- Open the document. Use the ia-extract skill for the facts.
- A screenshot the team has already placed beside the item is evidence for that item. Read it before answering, and give it as the source: sheet, the cell it sits on, and what it shows ("A301, picture at H26: approval screen dated 5 Mar 2025").
- If part of a picture is too small or unclear to read, say which part. Do not guess a date, an amount or a name from it. Answer Not evidenced for that attribute and ask for the original file or a clearer copy.
- A screenshot shows one moment of one screen. Note the date it was taken if it shows one, and whether it shows the item itself (its reference, date or amount) or only a similar screen.
- Record the fact, not only the tick: the date, the amount, the role of the approver.
- Recompute anything that can be computed: days between dates, amount against the threshold, cumulative value.
- Answer Yes, No, Not applicable, or Not evidenced.

Not evidenced is its own answer. It means the document that would show it was not in the files. It is not a No. List where you looked.

| Item | Ref / date / amount | A | Fact for A | B | Fact for B | Source |
|---|---|---|---|---|---|---|
| 1 | PO 0412, 3 Mar 2025, S$18,400 | Yes | approved by Director, limit S$50,000 | No | approval 5 Mar, order 3 Mar | approval email 5 Mar, order form |

## Step 5: Deal with every No and every Not evidenced

- Re-open the source and confirm the fact.
- Look for what could change the answer: a later document, an attachment, another folder, a waiver, a screenshot on the sheet that was not read.
- Take each one through the ia-evaluate skill before calling it an exception.
- Keep a list of what the client or the team would need to provide to clear each Not evidenced item.

## Step 6: Conclude on the test

State, in this order:
- Items tested, and the population they came from.
- For each attribute: the number of Yes, No, Not applicable and Not evidenced.
- Exceptions that passed the conclusion gate, with item references, amounts and dates.
- Items cleared, each with its reason.
- What was not tested and why.

Do not write "no exception noted" if any item is Not evidenced. Write the count that is satisfied and the count that is open.

## Checking a test the team has already done

- Read the rule they tested against, then the attributes. Do the attributes cover the rule?
- Check each tick against the fact recorded in the same row. A tick beside a note that says the document was missing is not a pass.
- Check each tick against the screenshot beside it. Does the picture show this item, and does it show what the tick claims? A tick with a picture of another item, or of a screen that does not show the attribute, is not a pass.
- Check the conclusion against the rows. A summary of "no exception" above rows that show exceptions is the most common error.
- Check the sample against the title of the test.
- Report differences as review points for the team, with tab and row.

## Output

1. One line: the control tested and the result in numbers.
2. The attribute table, or the name of the work programme sheet whose design was used.
3. The testing table, in the columns of the engagement's own sheet where one exists.
4. Exceptions and open items, each with what would clear it.
5. Pictures: how many are on the test sheet, how many you read, and any you could not read, with the cell each sits on.

No narrative beyond that unless asked.
