# ia-record — changelog

| Date | Version | Change |
|---|---|---|
| 2026-12-19 | 1.3 | Real Excel dates: an entry gives `date` as YYYY-MM-DD in place of `value`. The cell keeps its own date format, or gets `d mmm yyyy`. A date typed as a text value gets a warning. |
| 2026-12-19 | 1.2 | Line breaks in a value are written the way a cell holds them. A workbook part that is not UTF-8 stops with a clear message instead of a crash. Found by tests on odd values, a second fill, a table and a 600-cell fill. |
| 2026-12-19 | 1.1 | Fills inside the file instead of rebuilding it: every part but the filled cells is kept as it was, so charts, drop-downs, data bars, comments and shapes survive, and the stop list and `--force` are gone. Filled cells keep their own, row or column format. Excel recalculates on opening. The check compares the file part by part. |
| 2026-12-18 | 1.0 | First release. |
