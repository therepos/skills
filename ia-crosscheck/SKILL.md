---
name: ia-crosscheck
description: Check that documents which should agree with each other do agree, before they are sent or signed. Use this whenever the user is about to issue or send a report, a workpaper, a summary, a reply to queries or a management letter, asks for a sanity check, a final check or a tie-out, or has just changed one document and needs to know what else must change. Covers numbers, counts, references, ratings, names, dates, cross-references and tables that map one thing to another.
---

# Consistency check

Reviewers and clients rarely find the hard errors. They find the place where page 4 says nine and the appendix says none. Each such gap costs trust in everything else. This check finds them first.

It compares documents with each other and each document with itself. It does not judge whether the conclusions are right. That is the ia-verify skill.

## Step 1: List the documents and what links them

Typical set: the report, each workpaper it draws on, the summary or lead sheet, replies to reviewer queries, emails to the client. Use the latest version of each. Say which version you read, with file name and date.

For each pair, name what should agree: test results, exception counts, sample sizes, populations, amounts, ratings, finding references, people responsible, dates.

## Step 2: Build the register

Go through each document and record every item of these kinds, with its location:

- Numbers: counts, amounts, percentages, sample sizes, populations, dates and periods.
- Results: "no exception", "N exceptions", "implemented", ratings.
- References: finding numbers, appendix references, clause numbers, tab names, document titles.
- Names and roles: people responsible, divisions, suppliers, systems.
- Mappings: any table that assigns one thing to another, such as findings to root causes, findings to owners, tests to results.

| Item | Document A (location) | Document B (location) | Agree? |
|---|---|---|---|

## Step 3: Check each document against itself

- Totals: recompute every total and subtotal in every table.
- Counts in the text against the tables they describe. "3 contracts" above a table of 3 rows. "2 did not apply and 1 was not tracked" adds to 3.
- Percentages against their numerator and denominator.
- Summary against body: every finding in the summary appears in the body with the same title and rating, and the reverse.
- Mapping tables against the body: each finding's category in the appendix matches the category stated in the finding itself. Changing one and not the other is common.
- Cross-references point to something that exists and says what is claimed.
- Periods and "as at" dates are the same wherever the same test is described.
- Terms: the same thing has the same name throughout.
- Leftovers: placeholders, highlights, tracked changes, comments, names in the file properties, text from another client or a template.

## Step 4: Check the documents against each other

- Each result in a report appendix agrees with the workpaper summary for the same test, in count and in wording. "No exception" in one and "4 exceptions noted, no finding proposed" in the other is a break.
- Each reply to a reviewer agrees with the workpaper it refers to. A reply that says "updated" is checked against the tab.
- Each fact in a finding agrees with the testing table: counts, amounts, dates, references.
- Quotes of the client's documents are exact. Compare word for word.
- The person responsible and the division are current.

## Step 5: After a change, trace it

When one thing has changed, list every other place the same item appears and check each. Typical chains:
- a root cause changes: the finding, the root cause appendix, the summary;
- a count changes: the finding text, its table, the executive summary, the appendix of results, the workpaper summary, any reply that quoted it;
- a finding is added, dropped or renumbered: every cross-reference, the summary table, the counts by rating, the mapping tables;
- wording of a recommendation changes: the management response still answers it.

## Output

Line 1: CONSISTENT, or the number of breaks found.

Then only the breaks:

| No | Item | Says here (document, location) | Says there (document, location) | Which is right, if the source shows it |
|---|---|---|---|---|

Then one line listing what was checked and found to agree, so the user knows the coverage.

Do not list items that agree one by one. Do not comment on style. Do not suggest rewording unless the wording is the inconsistency.
