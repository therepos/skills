# ia-extract — changelog

| Date | Version | Change |
|---|---|---|
| 2026-12-18 | 1.2 | `can_read.py`: what the sandbox can open, and a verdict per file before it is read (password, old format, scanned PDF, damaged file, embedded files). A file that cannot be read goes in the reading log with the reason. |
| 2026-12-18 | 1.1 | Scripts hold no backslash character, so a viewer that adds backslashes cannot corrupt them when the script has to be copied into the code sandbox. Output unchanged (36 saved emails and one workbook compared). |
| 2026-12-18 | 1.0 | First release. |
