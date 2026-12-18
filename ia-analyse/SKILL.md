---
name: ia-analyse
description: Run audit tests over a whole listing or data set, such as payments, invoices, purchase orders, vendor master, user access, payroll, claims, grants, journals or transactions. Use this whenever the user asks to analyse, match, reconcile, count, filter or find duplicates, splits, late items, outliers, gaps, round amounts or items outside a rule across a full population, asks to check or explain a result from such a test, or shares a large spreadsheet or CSV and asks what it shows.
---

# Data analytics

A full-population test is only as good as the data it runs on and the logic it uses. The count at the end is the easy part. The work is in knowing what the data is, proving the test does what it says, and sorting flagged items into false alarms and real exceptions with a reason for each.

All counting, matching and arithmetic is done in code or spreadsheet formulas. Nothing is estimated.

## Step 0: Follow the engagement's own work programme

If the engagement has a data analytics plan or a workpaper tab for this test, that is the design. Use its test definition and add your working columns to the right of its listing. Record the result in the wording and place its summary uses. If the plan has a gap, say so as a review point. If there is no plan for this test, define the test yourself in Step 2 and say that you did. Never restyle or rebuild the team's workbook.

## Step 1: Profile the data before testing it

Run `scripts/profile_listing.py <file> [sheet]` or do the same by hand. Report:

- Source: the system and report name, who provided it, when it was extracted, and the period it covers. The extraction date matters. A listing is a picture of one moment.
- Size: row count, column list, date range, total of each amount column.
- Level: what one row is. A line, a document, a person, an event. Say how many lines per document.
- Amount level: for every amount column, check whether it is a line amount or a document total repeated on every line of the document. If it is repeated, count it once per document in every total and in every test. Adding it over the lines overstates it.
- Keys: which column identifies a row, and whether it is unique.
- Values: for every column a test will match on, print sample values and read them. A header says what a column is meant to hold. Only the values show what it holds. Look for a prefix or suffix, two fields joined by a separator (such as a date and a number), leading zeros, mixed case and stray spaces. Split or clean such a column before matching on it, and say that you did.
- Look-alike columns: where two columns have the same or a similar header, compare their values, say how they differ, and say which one the test uses and why.
- Gaps: blank cells in key columns, months with no rows, negative or zero amounts, text in number columns.
- Control total: agree the row count and total to something independent, such as a ledger balance, a report total or the client's own count. If nothing is available, say so.

A CSV of 200 MB or more is profiled in parts by the same script (or add `--stream`). The stream profile prints what it did not check: duplicated rows, joined values, repeated document totals and look-alike columns. Check those yourself on the columns the test will use. Read such a file in parts in your own code too, and load only the columns the test needs.

Do not start testing until this is written down. Many false results come from a row being a line when it was assumed to be a document, or from a period that is shorter than assumed.

## Step 2: Write the test as a rule

State each test in one sentence that someone could program:

"Flag a pair of rows when the supplier ID, the supplier's invoice number and the amount are the same and the document numbers differ."

For each test state:
- the columns used,
- the level it runs at (line or document),
- what counts as a match (exact, ignoring case and spaces, within a tolerance),
- what it will not catch. Every test has a blind spot, such as rows with a blank key.

## Step 2a: When the test joins two or more files

A test that compares one listing with another (credits against spending, payments against approvals, users against staff) can go wrong in the join before any rule is applied.

- Profile each file by itself first (Step 1). Note the period and the extraction date of each. Two extracts taken on different days will disagree at the edges, and that is not an exception.
- Run `scripts/match_keys.py <file A> <key A> <file B> <key B> [amount A] [amount B]`. It counts keys and does not print them, because a key is often an identity number.
- Read what it prints before joining:
  - Shape. If a key is on more than one row on either side, a plain join repeats rows and overstates amounts. Add up each side per key first, then compare.
  - Keys as written against keys cleaned. If the two lines differ, the key is written differently in the two files. Clean it, and say that you did.
  - Only in A, only in B, blank keys. Each is a count and an amount that the test cannot speak for. Report them as not assessed, or explain them.
- Tie out both sides: blank key + in both + only in one file = the total of that file, and each file's total agrees to its own control total.
- Every file that reduces or cancels an amount is part of the test: refunds, reversals, clawbacks, cancellations. Ask whether one exists before reporting an excess, and state the result net of them.
- If the items left over sit at the start or the end of the period, or the totals differ by a few days' activity, test the extract-timing explanation in ia-evaluate before any other.

## Step 3: Prove the test works

Before trusting a result:
- Plant a case in a copy of the real data: copy one real row, change only its document number, and confirm the test flags it. A made-up table does not prove this, because the real columns may be in a different format.
- Check one flagged item and one unflagged item by eye against the raw rows.
- Count the rows the test could not assess (blank keys and so on) and report that number.

A result of nil is a claim, and the most common cause of a false nil is a key column that never matches because of its format. Before reporting nil:
- Show sample values of each key column, as in Step 1.
- Rerun the test with each key column cleaned (case, spaces, prefixes, separators) and with each look-alike column in its place.
- Rerun it once with one key dropped. If the looser test flags items, say why each group is not a hit under the full rule.
Report nil only when all of these agree. Otherwise report what the cleaned test found.

## Step 4: Run it and keep the workings

- Keep the code or the formulas. In a workbook, use formulas that recalculate, not pasted values.
- Show the output exactly as the code printed it. Do not retype it or tidy it.
- For any figure that will be relied on, run the code a second time and confirm the two runs agree.
- Add test columns to the right of the original listing. Do not delete or reorder the client's rows.
- Report the result at the right level: "18 lines, being 4 documents, being 2 pairs".

## Step 5: Sort flagged items into false and real

A flag is not an exception. For each flagged item or group, look at the other columns and decide:

- FALSE EXCEPTION: the data itself shows it is not what the test was looking for. Record the reason from the data, such as different invoice numbers or different billing periods. One reason per group. "Not a duplicate" alone is not a reason.
- TRUE EXCEPTION: it is what the test was looking for. Record the facts.
- CANNOT TELL FROM DATA: needs a document. List what is needed.

A count of flags is not a result. Thousands of flags handed back unsorted are of no use to the user and usually mean the rule is too loose.
- Narrow with the other columns until every group is false, true or cannot tell. Useful columns are the supplier's own invoice number, the description or memo, the billing period, the purchase order and the dates.
- Before calling a pair true or false, look for entries that cancel it: credit notes, reversals, refunds and adjustments for the same supplier. Search every text column for the invoice number, not only the key column, because a credit often quotes it in a memo or reference. A credit may be split over several lines or documents, so compare the total. Check whether the credit and a payment share a payment reference. State the net effect.
- A recorded credit or refund shows the entry was reversed in the books. It does not show that the money came back. Say which of the two the data supports.
- The "cannot tell" list must be short enough to check against documents. List every item on it with its row number, document number, date and amount.
- If a test still flags more than can be sorted, tighten the rule, say how, and report both counts.

Rules:
- Reasons come from the columns, not from what is likely.
- Where many items share a pattern, state the pattern and the count, and show the check that proves all of them fit.
- A true exception that was later corrected, or that is small, is still a true exception. Record it, with the correction. Whether it is reported is the user's decision.

Take true exceptions and anything unexpected through the ia-evaluate skill. Pay attention to its family A. Extract timing, cut-off, and line against document level explain a large share of surprising results in data tests.

## Step 6: Tie out

- Flagged = false + true + cannot tell. Show the three numbers.
- Rows tested + rows not assessed = rows in the population.
- If the same figure appears in a summary, a workpaper tab and a report, all three agree.

## Step 7: State the limits

Say what the test did not cover: periods outside the listing, rows with blank keys, fields not provided, items that need documents. A reader must not take "no exception" to cover more than was tested.

## Output

1. One line: the test, the population and the result in numbers.
2. Data profile: source, extraction date, period, rows, level, control total.
3. Results table.

| Test | Rule in one sentence | Flagged | False | True | Cannot tell | Not assessed |
|---|---|---|---|---|---|---|

4. True exceptions with document references, amounts and dates.
5. Reasons for false exceptions, by group, with counts.
6. Limits.

Wording for a summary line when exceptions are real but not proposed as findings: "N exceptions noted. No finding proposed because [reason from the data]." Never shorten this to "no exception noted".
