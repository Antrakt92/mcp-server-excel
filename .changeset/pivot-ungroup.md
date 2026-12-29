---
"excelmcp": patch
---

PivotTable ungroup-field now checks for a child field before calling Excel. Passing a numeric source field used to remove its interval groups and then report failure. Use the generated parent field returned by group-items for manual groups.

Manual group-items now requires two distinct items and checks for overlapping selections and conflicting group names before Excel can change the report.
