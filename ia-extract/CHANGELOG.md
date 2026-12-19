# ia-extract — changelog

| Date | Version | Change |
|---|---|---|
| 2026-12-19 | 1.4 | `extract_workbook.py` lists pictures in a workbook saved by a program other than Excel (it looked for one tag prefix only and found none), and gives the cell as a reference such as H26. Same 16 pictures as before on a real Excel workbook. |
| 2026-12-19 | 1.3 | `can_read.py`: one unreadable file no longer stops the whole table; a UTF-16 text file and a damaged PDF get the right message; a folder is named as a folder. |
| 2026-12-18 | 1.2 | `can_read.py`: what the sandbox can open, and a verdict per file before it is read (password, old format, scanned PDF, damaged file, embedded files). A file that cannot be read goes in the reading log with the reason. |
| 2026-12-18 | 1.1 | Scripts hold no backslash character, so a viewer that adds backslashes cannot corrupt them when the script has to be copied into the code sandbox. Output unchanged (36 saved emails and one workbook compared). |
| 2026-12-18 | 1.0 | First release. |
