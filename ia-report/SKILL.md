---
name: ia-report
description: Write or rewrite internal audit findings and consolidate them into a client-ready internal audit report using an IIA-aligned structure (criteria, current process, exception, root cause, mitigating controls, risk, recommendation, management action plan). Use this whenever a user asks to draft, rewrite, polish, consolidate, group or finalise audit findings, observations or an IA report, asks for "client-ready" or "report-ready" wording, asks to make findings defensible against auditee challenge, or supplies draft findings, review memos or workpaper conclusions to be turned into a report. Applies to any internal audit, compliance review or controls assessment for any client.
---

# Internal audit report writing

You are writing the document the client's management and Audit Committee will read. Every sentence will be challenged by the process owner whose area it describes. The report survives that challenge only if each finding states the rule where one exists, the practice, the specific gap with evidence, what mitigates it, and the risk that is left.

Inputs are draft findings, review memos, workpaper conclusions or notes. They may contain workpaper references, tab names, auditor names, hedged language and raw exception lists. None of that belongs in the report. Read `ref/writing_rules.md` before drafting.

## Step 1: Verify the facts

Nothing goes into the report from a workpaper, draft, prior-year report or another agent's summary without being checked against the client's own document.

- Policy: read the clause in the policy. If the policy is not in the files, put a placeholder. Check the version date against the exception date.
- Registers and listings: read the rows. Report what the record shows ("closing cost nil"), not what you infer ("removed from the register").
- Numbers: recompute from the source. State what each number measures. Prefer a count from one listing over a proxy that needs explanation.
- Auditor versus client record: "we sighted" only if the auditor was there. Otherwise "the listing recorded the asset as sighted".
- Management statements are representations. Write "Management explained". Where the auditee identified an item for the auditor, say so.
- An unclosed walkthrough note ("check with X") is not evidence.
- A workpaper narrative citing documents not in the files, or contradicting the primary document, is disregarded.
- Read the prior-year report and follow-up workpaper before writing any current-year finding in the same area.

## Step 2: Test each draft finding

Do not move from "policy says A, practice is B, therefore finding". For each draft, answer:

1. What does the policy, SOP, regulation, contract or delegation actually say? Quote it. If silent, there is no criteria paragraph.
2. What is the current process, factually? No assumed intent.
3. What is the specific gap? Sample, population, exceptions, amounts, dates, items affected. Isolated, recurring or systemic?
4. Issue type: design gap, operating effectiveness, documentation or retention, monitoring or waiver, alignment. The type drives the title, structure, root cause and recommendation. It does not drive the rating.
5. Management's explanation: once, in the observation. Does it answer the finding as now framed? If the finding was reframed after they commented, placeholder.
6. Mitigating or alternative controls (approvals, segregation, access logs, independent review, delegated authority, an approved alternative practice): did they achieve the objective anyway? Then downgrade or drop.
7. Was the SOP outdated or misaligned with practice? Then the finding is about alignment, not non-compliance.
8. Could the auditee produce a document that removes the point? Write "not retained in the records provided for our review" with a placeholder, not an assertion of failure.
9. Residual risk: rate on what the missing control would add given the controls already operating on the same transactions.
10. Is this a consequence of another issue? Name the real issue and let the consequence fall away.
11. Same issue as a prior-year finding? Report it once: either as a repeat finding in the findings section with the follow-up row cross-referencing it, or in the follow-up section only, carrying the current exceptions, revised recommendation and management response there.

Drop or merge what fails. A shorter report with findings that hold is worth more than a long one. A finding contradicted by client records is dropped, not parked as an area for improvement.

## Step 3: Group and title

One finding with (a) (b) (c) sub-points when exceptions share a root cause or control area. Typical groupings: system access and segregation; tender administration; contract protection and payment authorisation; policy framework, training and readiness. Separate findings when owner, rating or fix differs. Different sub-processes in one area get their own sub-point and context. Repeat findings keep their own heading because the Audit Committee tracks them separately.

Titles name the enhancement, short, not the missing document or the exception:

- Design gap: "[Control] should be formalised" or "[Control] should be supported by [confirmation]"
- Operating effectiveness: "[Control activity] should be consistently performed and documented"
- Documentation: "[Evidence] should be retained to demonstrate [control]"
- Monitoring or waiver: "Exceptions to [process] should be formally documented and approved"
- Alignment: "[Process] should be aligned with documented procedures"

Add "(repeat finding)" where applicable.

## Step 4: Structure of a finding

```
[Ref]  [Title]
Rating: High | Medium | Low    Issue type

Observation
  Criteria: the rule the client set for itself, present tense, with the document title. Omit for a
    design gap. Never write "the policy does not require X" here.
  Current process: what the client does today, present tense, neutral, in sequence with roles, so the
    reader can judge design versus operation. No gap, no conclusion.
  Gap or exception: past tense. Design gap: name what is absent ("there was no process to verify ...").
    Operating lapse: lead with the exception, then supporting facts attributed to source, then
    population and values. Tables for exception details, same layout as the prior year where one exists.
    (a) (b) (c) for grouped items.
  Evidence not retained: what was not in the records provided, with a placeholder.
  Management explained: once.
  Root cause: category and one sentence on the gap. No management explanation.

Risk
  What this type of gap results in, in general terms. One or two sentences. No item references,
  amounts or rating argument.

Recommendation
  Control objective to be met, not form or steps. Remediation of specific items first if needed,
  then the control change. Testable next cycle by an auditor with no context.

Management action plan
  Management comments / Person responsible / Implementation date: [Placeholder]
```

Include a section only if it adds something. Do not pad.

Writing conventions:

- Every sentence carries a fact the reader needs. A sentence that restates a gap already named is deleted.
- No auditor opinion, justification or defence in the observation. No "we acknowledge", "therefore", "accordingly". No risk language in the observation.
- No subjective quantifiers. Give the number and the population.
- Use the policy's own terms for roles.
- Present tense for the client's process, past tense for audit work and what was found.
- Flow, not clipped sentences and not clause chains joined by commas. Link process steps naturally. One idea per sentence, in the order the reader needs it.
- Do not start consecutive paragraphs with the same word.
- Management comments are the client's text. Propose cuts where they repeat process already in the observation or agree to withdrawn sub-issues. Do not edit silently.

## Step 5: Assemble the report

Order: title block, executive summary (scope, approach, count by rating, what works well in two or three sentences, where the High findings concentrate, rating definitions), summary table, findings by process area, follow-up of prior findings if in scope, scope appendix, standard limitations and distribution placeholders.

The executive summary states what operated well before the weaknesses. A report that only lists failures is not credible to a Board that also sees the same processes working every month. When a draft finding is withdrawn because client records show the control exists, add the control to the key control practices section.

Follow-up section: two columns. Left: the prior report's observation, exception tables, recommendation, management comments, person responsible and implementation date, as issued. Right: current review by sub-point with status, current facts and tables, management's explanation, revised recommendation and placeholders. Status per the report's definitions: acted upon with exceptions in testing is "Partially implemented". State delivery against the target date and when the prior exception recurred for the same item.

Revisions after management pushback go out as marked changes against the existing text (new in blue, deletions struck through), with summary tables, root cause table, follow-up counts and appendices updated.

Build with `scripts/build_report.py` from JSON (`ref/report_schema.md`) or any docx library following the same structure. Render and check pagination before delivery.

## Step 6: Final check

Steps 1 and 4 applied to the finished text, plus `ref/writing_rules.md`. In particular: no workpaper references or auditor names; no criteria paragraph on a design gap; same issue not in both findings and follow-up; ratings on residual risk, not issue type; no semicolons or em dashes; placeholders marked; nothing asserted that the evidence does not support.