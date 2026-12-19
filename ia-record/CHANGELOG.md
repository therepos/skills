# ia-record — changelog

| Date | Version | Change |
|---|---|---|
| 2026-12-19 | 1.1 | Fills inside the file instead of rebuilding it: every part but the filled cells is kept as it was, so charts, drop-downs, data bars, comments and shapes survive, and the stop list and `--force` are gone. Filled cells keep their own, row or column format. Excel recalculates on opening. The check compares the file part by part. |
| 2026-12-18 | 1.0 | First release. |
