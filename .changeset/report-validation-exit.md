---
"excelmcp": minor
---

**Workbook checks and shutdown.** `session test` in the CLI and `file_read` action `test` in MCP now return `nativeExit` when available. Validation, close and sheet transfers report abnormal or unreadable exit codes separately from the command result. Check the warning before continuing and avoid repeating a confirmed write.
