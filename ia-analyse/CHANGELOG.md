# ia-analyse — changelog

| Date | Version | Change |
|---|---|---|
| 2026-12-18 | 1.2 | Amount level: a document total repeated on every line is counted once per document, and the profile script reports such columns. Cancelling entries are searched by invoice number in every text column and compared in total. A recorded credit is not proof of cash recovered. |
| 2026-12-18 | 1.1 | Key columns are read by value before matching; look-alike columns compared; a nil result needs a planted case in the real data and reruns on cleaned and looser keys; flags must be sorted to a short list with cancelling entries checked. The profile script prints a sample value per column, joined values and look-alike columns. |
| 2026-12-18 | 1.0 | First release. |
