---
"excelmcp": patch
---

Concurrent close requests for one workbook session now return busy while the first close is running. Shutdown reports the active close and leaves its Excel process alone, including any owned workbook in that same process.
