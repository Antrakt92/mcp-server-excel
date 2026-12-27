---
"excelmcp": patch
---

Overlapping areas now return each cell once when reading formatting, protection or spill details. Range geometry requires one rectangle, so callers can no longer mistake the first area's dimensions for the whole selection.
