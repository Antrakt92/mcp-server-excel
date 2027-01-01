---
"excelmcp": patch
---

**Copying sheets between files.** Use `targetFile` and `targetSheetName` from `copy-to-file` to locate the saved copy even if Excel renamed a duplicate tab. A failed Save As keeps the open destination reserved.

**Recovering a failed transfer.** A cancelled destination save can leave Excel showing a clean workbook. A recovery save now retries that destination before saving a sheet deletion in the source. Inspect both workbooks before choosing to save or discard.
