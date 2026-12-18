# JSON schema for scripts/build_report.py

{
 "client": "Client name",
 "title": "Internal Audit Report",
 "subtitle": "Process areas covered",
 "period": "1 August 2025 to 31 July 2026",
 "report_date": "[Placeholder]",
 "status": "Draft for management response",
 "exec_summary": ["paragraph", "paragraph", "paragraph"],
 "rating_definitions": "High: ... Medium: ... Low: ...",
 "sections": [
   {"heading": "3. Procurement and Payments",
    "findings": [
      {"ref": "1.1", "title": "... should be strengthened", "rating": "High",
       "type": "Control design gap and operating effectiveness lapse",
       "obs": ["criteria paragraph", "current process paragraph", {"sub": "(a) ..."}, {"sub": "(b) ..."}, "Mitigating controls considered. ...", "Root cause. ... Management explanation: [Placeholder]."],
       "risk": ["..."],
       "rec": ["...", "..."],
       "mgmt": "Management comments: [Placeholder]",
       "person": "Person responsible: [Placeholder]",
       "date": "Implementation date: [Placeholder]"}
    ]}
 ],
 "followup": {"intro": "...", "rows": [["Ref","Prior finding","Due","Status","Basis"]], "findings": []},
 "appendix": ["scope paragraph", "..."]
}

Strings in "obs" are body paragraphs. Objects with key "sub" are indented sub-points.
Sections and followup are optional. A summary table of all findings is generated automatically.
