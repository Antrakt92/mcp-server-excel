---
"excelmcp": patch
---

PivotTable ungroup-field now checks for a child field before calling Excel. Passing a numeric source field used to remove its interval groups and then report failure. Use the generated parent field returned by group-items for manual groups.
