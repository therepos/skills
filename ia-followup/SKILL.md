---
name: ia-followup
description: Review the follow-up of prior internal audit findings to confirm whether management's stated implementation status (fully implemented, partially implemented, not implemented) is supported by evidence, and produce a status table plus revised findings only for items not fully implemented. Use this whenever a user uploads a follow-up workpaper, a tracker of prior audit issues, a management action status update or an "issues raised in the prior report" tab and asks to review, validate, verify, re-audit or report on implementation status, or asks which prior findings should be reissued. Also use when a workpaper review surfaces prior-year items that were followed up in other tabs. Works for any client or audit scope.
---

# Follow-up review of prior internal audit findings

The follow-up section is the part of the report the Audit Committee reads first, because it shows whether management does what it commits to. It is also the part most likely to be overstated, because the same team that raised the finding wants to close it and management wants it closed. Your job is to confirm each closure independently and to report only the exceptions in full.

## Ground rules

- If an item is confirmed as fully implemented, do not rewrite the prior observation or recommendation. State the basis for closure in one or two sentences and move on.
- If an item is partially implemented or not implemented, write a revised finding in full using the `ia-report` skill structure, referencing that it is a repeat and how many cycles it has been open.
- If an item was raised in the prior report but does not appear in the follow-up summary, that omission is itself a finding, rated High when the omitted item has an adverse status.

## Step 1: Reconstruct the full list of prior findings

Start from the prior report, not from the follow-up summary. List every finding number, title, agreed action, person responsible and committed implementation date. Then compare with the follow-up summary tab. Items followed up in other workpapers (for example programme findings followed up inside the programme testing file) must be pulled into the same list. Summaries that show only the items that closed cleanly are a common failure.

If the prior report is not available, reconstruct the list from every place in the file that quotes "issues raised in [date] report", and state that the list is reconstructed.

## Step 2: Test each closure against the whole recommendation

For each item, extract the workpaper cells and images (use the extractor from `ia-review` if available) and answer:

1. What did the recommendation require, element by element? A recommendation with three elements needs three pieces of evidence.
2. What did management commit to, and by when?
3. What evidence is on file, and what is its date? Evidence dated after the committed date, after the audit period, or after fieldwork began does not demonstrate implementation by the due date. A file placed on a shared drive during fieldwork is the classic example.
4. Was the outcome tested, or the process? A notification made on day 7 of a 7 day limit shows the outcome once. It does not show the checklist, owner and lead time that the recommendation asked for.
5. Was the evidence tested against the rule in force at the time of the event, or against a guideline written afterwards?
6. Is the sample period correct? A control effective from January cannot have a twelve month population.
7. Does the tab conclusion match the summary conclusion word for word?

Classify: Fully implemented, Partially implemented, Not implemented. Where evidence could exist but was not sighted, say "to be sighted" with a placeholder rather than downgrading on suspicion.

## Step 3: Rate repeat items

- Second cycle open: keep the original rating or raise it one level.
- Third cycle open: High regardless of amount, with a recommendation that the Audit Committee receives implementation status at each meeting until closed.

## Step 4: Output

Use `ref/status_table.md` for the table format. The output has three parts:

1. Status table covering every prior item: reference, prior finding title, committed due date, management's stated status, auditor's assessed status, basis in one or two sentences.
2. Revised findings in full for each item assessed as partially or not implemented, written in the report structure (criteria, current process, exception, root cause, mitigating controls, risk, recommendation, management action plan). State what was done and what remains, so management gets credit for progress and the Committee sees the gap.
3. Review points for the engagement team where the follow-up file itself has quality problems: wrong process name in headers, wrong population, superseded tabs, conclusions that differ between tab and summary, missing sign-offs.

Writing rules follow `ia-report`: no semicolons, no em dashes, no workpaper references in client wording, no fabricated management comments, placeholders where facts are missing.
