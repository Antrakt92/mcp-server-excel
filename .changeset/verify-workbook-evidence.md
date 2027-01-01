---
"excelmcp": patch
---

Print audits now count array formula results inside the requested area even when the formula starts elsewhere. Missing visible results make the print status unknown. Unsupported arrays and expansion limits report incomplete coverage in both detail and summary modes.

Form screenshots identify the window in MCP and CLI metadata, including file output, without inventing a worksheet address. Destination checks reject a trailing line feed on a single-cell address before Power Query replaces a load destination on a new sheet.
