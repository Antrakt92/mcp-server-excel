---
"excelmcp": patch
---

Keep single-cell find and replace inside the requested address. Fill and series now require both a source and a destination. Range writes reject NUL and overlong entries before Excel can truncate them. Cross-file worksheet transfers reject CSV and text targets, require a macro-enabled target for VBA projects, and check sheet counts before saving.

Print audits separate errors whose visibility is unknown. Package checks reject ambiguous sheet lists and avoid using unrelated style definitions to decide whether a print area can be inspected.

Hidden opens of recognized local IRM/AIP workbooks direct the user to interactive Excel before launching it.

MCP batch receipt lookups keep the original operation name when known. Cancelling a receipt or process diagnostic lookup leaves Excel's window alone.
