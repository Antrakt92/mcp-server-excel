---
"excelmcp": patch
---

`vba.replace-module` and `vba.update` keep an existing procedure in place when the edit can be isolated to one supported body. Unchanged source is left in place. Structural edits and modules with conditional directives use a full rewrite, which warns callers about assigned shortcuts and other macro options.
