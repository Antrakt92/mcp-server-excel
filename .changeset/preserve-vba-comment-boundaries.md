---
"excelmcp": patch
---

VBA edits now respect comments that continue onto another line, including text that looks like an End Sub statement. If a procedure replacement would carry a comment into the next procedure, `replace-procedure` stops before writing. Quotes in bracketed sheet references no longer mask changes to nearby string literals.
