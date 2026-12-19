# ia-coordinate — changelog

| Date | Version | Change |
|---|---|---|
| 2026-12-19 | 1.3 | `log.py` stops if the Log holds charts, pictures, pivot tables or threaded comments, which it cannot keep. The Log template counts and drop-downs now reach row 5,000 (they stopped at 200, so the State counts went wrong on a long Log). |
| 2026-12-18 | 1.2 | `log.py`: the planner adds the accepted rows of every report to a copy of the Log and hands it back, so nobody pastes rows into cells and parallel chats cannot overwrite each other. Refuses clashing numbers, empty required columns, values a column does not accept and identity numbers. New State entries go on top. Every reply that leaves the user something to carry ends with "Do next": numbered steps in order, and which chats are still to report. Every prompt and every step that opens a chat names the agent and the model to pick, taken from the Rules. |
| 2026-12-18 | 1.1 | Coverage before closing: every file in the Files sheet is cited, a duplicate, another team's, not relevant or unreadable, and the counts add up. Set-up: links for every file at the start, and unreadable files found on day one. Workpaper output is a filled copy from ia-record. |
| 2026-12-18 | 1.0 | First release. |
