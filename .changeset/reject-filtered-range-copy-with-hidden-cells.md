---
"excelmcp": patch
---

`range.copy` stops before pasting if an active source filter and hidden rows or columns could make Excel shift cells. Copying a fully visible source rectangle still works.
