---
name: ia-evaluate
description: Run this before stating any exception, anomaly, finding, "no exception noted" conclusion, or question to be sent to the client or auditee. Use it whenever documents or data show something unexpected, whenever a test result is about to go into a workpaper, reply or report, and whenever the user asks "is this an issue", "should we raise this", "do we need to ask the client" or "can we close this". It makes alternative explanations get listed and tested against the evidence before anything is concluded.
---

# Conclusion gate

Most wrong audit conclusions are not calculation errors. The number is right and the story attached to it is wrong. The usual cause is that the first explanation that fits gets accepted, and nobody checks whether a different explanation fits the same facts better. This gate exists to stop that. It applies to every engagement and every type of test.

Work through the steps in order. Do not skip a step because the answer seems obvious. The cases that go wrong are the ones that seemed obvious.

## Step 1: Reproduce it

Recompute the count or amount from the source yourself, with code or formulas. State the population (rows, period, total) and what the number counts. If you cannot reproduce it, stop and say so. Nothing can be concluded from a number that cannot be reproduced.

## Step 2: State the observation with no story

Write what the evidence shows in neutral words, with no cause and no blame.

- Good: "In the listing provided, 37 invoices show a payment date earlier than the approval date, S$48,300 in total."
- Not yet: "Payments were made without approval."

The second sentence is an explanation, not an observation. Keep the two apart for the rest of the gate.

## Step 3: List the explanations

List at least three. Take at least one from family A every time, because it is the family most often forgotten.

A. The evidence is the problem
- The extract was taken at a point in time and things changed afterwards.
- Cut-off: the period of the listing differs from the period of what it is compared with.
- Part of the data is missing: a month, a file, a tab, a filter left on.
- Line level against document level: one invoice in several lines, one person with several records.
- A field means something different from what its heading suggests.
- Signs, currency, units, tax included or excluded.
- Two versions of the same document, or two systems that record at different times.

B. The test is the problem
- The wrong rule, or a version of the rule that was not in force at the time.
- The wrong population or the wrong sample.
- A formula or matching key that does not do what was intended.
- A threshold read as inclusive when it is exclusive, or the reverse.

C. There is a legitimate reason
- An approved waiver, exception or delegation.
- Another control achieved the same objective.
- A timing difference that later reverses.
- The policy allows it.

D. It is a real exception
- The control did not operate.
- The control is not designed to catch this.
- An error.
- A possible irregularity.

## Step 4: Say what each explanation predicts

For each explanation, write one line: "If this were the cause, we would see ...". Look for the thing that differs between explanations. Useful questions:

- When: are the cases spread across the whole period, or bunched in one month, one file or one date?
- Where: one unit, one person, one supplier, one system, or spread across all?
- How much: round amounts, amounts just under a limit, the same amount repeated?
- What else would exist: a reversing entry, an approval, a later status, a matching document?

An explanation that predicts nothing that can be checked is not yet useful. Reword it until it does.

## Step 5: Test on every case

Run each check on all the exception items, not on a few of them. A sample can show that an explanation is possible. Only the full set can show that it accounts for everything.

Record the result for each explanation as one of:
- SUPPORTED: all or nearly all cases fit. Give the count, such as "37 of 37".
- RULED OUT: the evidence contradicts it. Say how.
- CANNOT TEST: the files held do not allow it. Say what would.

If the cases split, say so. Some may be explained and some may be real.

## Step 6: Classify

- Real exception. D is supported and A to C are ruled out. This is a candidate finding. State the rule, the facts, the count and amounts, and what mitigates it. The user decides whether it is reported.
- Explained. C is supported. No exception. Record the reason and the evidence for it, item by item where the reasons differ.
- Limitation of the evidence. A is supported. Not a finding. Record the limitation and whether a better extract is worth asking for.
- Test error. B is supported. Fix the test and run it again.
- Unresolved. Say so plainly. Name the one piece of evidence that would settle it.

## Step 7: Before proposing a question to the client

A question to the client is not free. It uses their goodwill, and it tells them what the auditor suspects. Before drafting one, answer three things:

1. Can the files already held answer it? Check again, including folders outside the obvious one.
2. Is the answer needed for the conclusion, or only interesting?
3. What does the wording imply? If it implies a fault, it needs the same proof as a finding.

If a question is still needed, describe what was seen and ask how it arises. Do not put your own explanation into the question as if it were a fact. Ask for the cheapest thing that settles it.

Order of preference for evidence: files already held, then the audit team, then the client.

## Step 8: "No exception" passes the gate too

"No exception noted" is a conclusion and can be wrong in the same way. Before writing it:

- Is the population complete for the period? Agree it to a control total.
- Would the test have caught an exception if one existed? Check the logic against a case that is known to be an exception, or build one.
- Does every item that was flagged and then cleared have its own recorded reason, taken from the data and not assumed?
- Were any items left out of the test? Say how many and why.

Items that were real but small, or real and later corrected, are exceptions that are not reported. Say so. Do not fold them into "no exception".

## Output

Give the result in this form and nothing more.

Observation: one neutral sentence with the count, amount and population.

| Explanation | Predicts | Result | Basis |
|---|---|---|---|
| one row per explanation | what would be seen | SUPPORTED / RULED OUT / CANNOT TEST | count and location |

Classification: one of the five in Step 6.

Not verified: what remains an inference, in one or two lines.

Next step: one line. If a client question is proposed, give the draft wording.
