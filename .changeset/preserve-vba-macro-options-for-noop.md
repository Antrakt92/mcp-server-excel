---
"excelmcp": patch
---

VBA module edits leave the stored source in place when the only difference is trailing spaces that Excel would remove. This avoids rewriting the module and losing macro options.
