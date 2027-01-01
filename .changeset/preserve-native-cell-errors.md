---
"excelmcp": patch
---

**Excel cell errors.** Named ranges distinguish Excel errors from literal labels and matching numeric codes through `valueType` for a single cell or `cellErrors` for an array. Workbook previews check the underlying type even when a number format displays an error label. The previews for removing duplicates and splitting text also preserve Excel errors.
