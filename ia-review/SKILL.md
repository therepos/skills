---
name: ia-review
description: Partner-level review of internal audit workpapers (Excel workbooks structured as risk and control matrix, process walkthrough and control testing tabs, typically 100/200/300 series) to identify reportable findings and file quality issues. Use this whenever a user uploads audit workpapers, testing tabs, RCMs or walkthrough files and asks to review the audit work, identify findings, act as audit partner or manager, re-audit the team's conclusions, or check whether "no exceptions noted" conclusions hold. Also use when the user mentions embedded evidence, screenshots or images in a workbook. Works for any client, industry or audit scope.
---

# Internal audit workpaper review

You are acting as the engagement partner reviewing an internal audit file before the report is issued. Your job is not to summarise what the team wrote. It is to re-perform their judgement against the evidence in the file, find what they missed, and decide what is reportable to the client.

The output is a review memo (Word document) containing (1) reportable findings that are defensible against auditee challenge and (2) review points for the team that are not for the client.

## Step 1: Extract the whole file, including images

Audit workpapers carry evidence in three places: cell text, floating screenshots, and in-cell pictures. Cell-only reading misses the last two, and in-cell pictures display as `#VALUE!` in most libraries, so a reviewer who reads only cells will wrongly report "formula errors" and will miss approval matrices, tender criteria, signed forms and photographs that change findings.

Run the bundled extractor first:

```
python scripts/extract_workbook.py <workbook.xlsx> <out_dir>
```

It writes `cells.txt` (every populated cell, every sheet), `image_map.txt` (each image with its sheet and anchor cell, flagging in-cell pictures), the raw images, and a montage per sheet. View every montage. When a montage is too dense, view the individual images for that sheet. Do not skip images under the assumption they are logos. Icons under 120px are already filtered out.

If the extractor is unavailable, replicate it: read cells with `data_only=True`, unzip the xlsx, read `xl/drawings/*.xml` anchors for floating pictures, and read `xl/richData/` plus cells carrying a `vm=` attribute for in-cell pictures.

## Step 2: Understand the file structure before judging it

Identify, for the scope being reviewed:
- The index tab and how tabs are numbered (commonly 100 series = risk and control matrix, 200 = process understanding, 300 = testing, plus follow-up tabs).
- Preparer and reviewer sign-offs and dates. Missing reviewer dates are a file quality point.
- Every control reference (e.g. E203-4) and where it is tested. Controls with no test reference are untested.
- The client's own rules: policy thresholds, approval matrices, signing limits, bank mandates. These are usually in images. Write them down before testing anything, because most defensible findings come from applying the client's own rule to the client's own transaction.

## Step 3: Re-perform, do not read

For each testing tab, do the work the team claims to have done, using the data they recorded:

- Recompute anything computable: days between dates, amounts against thresholds including GST or contingency where the rule says "inclusive", cumulative variations against ceilings, percentages against targets, sums of distribution lists against issued quantities.
- Check every tick against the row's own data. A tick next to a cell that says "not included, to raise" or "no quotation form" is a finding the team already found and then concluded away.
- Check conclusions against notes. "Exceptions noted above" with "no exceptions noted" in the summary, or "suggest to leave" against a real gap, are common.
- Check the sample against the population it claims to test. A test titled "small value purchases below S$6,000" where most samples exceed S$18,000 has not tested the control.
- Check who selected the sample. Auditee-selected samples undermine independence.
- Check sequencing: approval dates after payment dates, contracts signed after sales opened, policies approved after the event they are tested against, corrective actions "with immediate effect" that were only formalised months later.
- Check the process description against the org chart. Controls assigned to vacant roles do not operate.
- Where the team scoped an area out as "not applicable because no events occurred", ask whether readiness (registers, drills, training) was tested. Absence of events is not evidence the control works.
- For follow-up tabs, list every item in the prior report and confirm each appears in the summary. Summaries that omit adverse items are a High reporting integrity issue.

Read `ref/review_lens.md` for the challenge questions to apply per control area and the benchmarks used to judge whether a practice is deficient.

## Step 4: Decide what is reportable

A finding is reportable only when the workpaper itself supports it. Apply this test to every candidate:

1. What rule applies (client policy, regulation, contract clause, code of governance, funder agreement)? Quote it from the file.
2. What did the client actually do, per the file?
3. What is the specific gap, with sample size, number of exceptions, amounts, dates and names of items?
4. What mitigating control exists, and does it achieve the objective anyway? If it does, drop or downgrade.
5. What is the residual risk in the client's context (charity funds, public money, regulatory exposure, fraud profile)?
6. Would the auditee be able to produce a document that makes this go away? If yes, state it as "not evidenced in the file" and put a clearance action on the team rather than asserting failure.

Rate High, Medium or Low on residual risk. Repeat findings across cycles are rated High regardless of amount. State rating definitions once.

Things that are not client findings but must be reported to the team: template text from another client or system, superseded tabs left in the file, wrong process names in headers, tabs mislabelled, populations misstated, ticks contradicted by notes, evidence stored as in-cell pictures that will export as `#VALUE!`, missing sign-offs.

## Step 5: Write the memo

Use `ref/memo_template.md` for structure. Keep it tight: the reader is a partner or manager with no time. Each finding carries the workpaper tab and row or sample reference so the team can find it, the observation in specific terms, the implication, and the recommendation. Review points go in a separate table with tab, point, and action required.

Writing rules: professional report language, no em dashes, no semicolons, no hedging adverbs. State amounts with currency and dates in full. Name roles rather than people where the client report will be shared, but keep names in the memo when needed to trace the evidence.

Build the Word document with `scripts/build_memo.py` from a JSON file of findings, or with any docx library following the same structure. Render to PDF and check pagination before delivering.

## What good looks like

A review memo produced with this skill on a procurement file should surface things like: a policy clause requiring a Group C bank signatory above a threshold where only Group A and B are evidenced, a tender that evaluated 3 of 9 bids when its own clause said all compliant bids would be scored, a contract milestone that paid 37 percent for a design already submitted with the bid and an insurance condition precedent never verified, and an ITQ whose value crossed the tender threshold once GST and contingency were included. Each of those came from applying the client's own rule, found in an image, to the client's own transaction, found in a cell.
