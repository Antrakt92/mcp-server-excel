---
"excelmcp": patch
---

Batch input now accepts UTF-8 with or without a leading BOM and rejects malformed bytes before dispatch. Files with UTF-16 or UTF-32 byte order marks remain supported. Print audits flag ambiguous worksheet markup and reject duplicate cached values.
