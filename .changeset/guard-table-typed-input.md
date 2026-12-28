---
"excelmcp": patch
---

Table append now flags formulas and ISO dates that Excel would store as text. Use literal text mode when that is intentional. If Excel inherits Text formatting during expansion, check the reported table state before retrying because the new rows may already exist.
