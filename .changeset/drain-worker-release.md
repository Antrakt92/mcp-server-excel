---
"excelmcp": patch
---

When a worker shuts down normally, the controller now waits within the original deadline for its final release reply. A missing reply still counts as unconfirmed and no workbook operation is repeated.
