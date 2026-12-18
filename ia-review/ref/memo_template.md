# Review memo structure

Title block: client, scope, audit period, workpaper reviewed, review date, status (draft for team clearance).

1. Basis of review
   One paragraph: what was reviewed (tabs), that cell content and all embedded images were read (state the count and what the images contained), that findings are stated only where the workpaper supports them, and that unclear items are routed to team clearance rather than reported.

2. Summary of findings
   Count by rating. Rating definitions in one italic paragraph. Table: No., workpaper tab, finding title, rating.

3. Detailed findings (one per finding)
   Two-column table: Workpaper | tab and rows or samples referenced
                     Rating    |
                     Observation | facts only, with numbers, dates, names of documents, sub-lettered (a) (b) where several exceptions share a root
                     Implication | consequence and why the rating fits
                     Recommendation | actions matched to the root cause, specific enough to be tested next year
   Add a "Mitigating controls considered" sentence inside the observation where the auditee could argue the objective was met anyway.

4. Review points for the engagement team (not for management report)
   Table: Tab | Review point | Action required. Include mislabelled tabs, wrong headers, contradictory ticks, wrong populations, superseded drafts, in-cell pictures, missing sign-offs, sample selection by auditee.

Page footer with client, scope and page number.

Findings JSON for scripts/build_memo.py:
{
 "client": "...", "scope": "...", "period": "...", "workpaper": "...", "date": "...",
 "basis": ["paragraph", "paragraph"],
 "findings": [{"no": 1, "title": "...", "tab": "...", "rating": "High|Medium|Low",
               "obs": ["...", "..."], "impl": ["..."], "rec": ["...", "..."]}],
 "review_points": [["Tab", "Point", "Action"]]
}
