---
'excelmcp': patch
---

`audit-print` now reports a missing formula result when the saved numeric cache contains only empty or whitespace CDATA. An empty string result remains valid.
