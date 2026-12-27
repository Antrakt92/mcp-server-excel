---
"excelmcp": patch
---

If Excel cancels a sheet move between files, saving the retained session now writes the destination first. A second cancellation leaves the original sheet on disk, and you can still save the destination after closing the source without saving. If Excel returns from Save but cannot confirm the workbook state, the command reports the uncertainty without repeating the write.
