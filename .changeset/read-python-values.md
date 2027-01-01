---
"excelmcp": patch
---

**Python in Excel.** `get-result` checks for a Python formula and preserves negative numbers and text such as `#BUSY!` in Excel value mode. It rechecks results that change during a read and recognizes pending cloud responses even in narrow cells. `set-formula` rejects return types other than 0 or 1 before writing a cell.
