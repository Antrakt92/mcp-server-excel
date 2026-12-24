---
"excelmcp": patch
---

Read values and formulas from the original Excel range when a single tile covers it. Full-page reads also avoid creating an identical subrange. The existing read limits and error addresses are unchanged.

Discovery now reports a registered Excel process with no discoverable workbook window. Session lists mark stale state as `lastKnown` when worker status is unavailable.
