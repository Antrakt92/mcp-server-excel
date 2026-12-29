---
"excelmcp": patch
---

If closing a single-workbook session with save enabled leaves unsaved edits, the session reports whether Excel acknowledged a write. This helps distinguish a cancelled save from a successful save followed by another edit. Check the retained workbook and the file before retrying.
