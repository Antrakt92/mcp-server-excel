---
"excelmcp": patch
---

**Session recovery.** When a busy controller has a control pipe but no CLI startup marker, `session list` and `service status` wait within their normal deadline. A busy endpoint no longer looks like a stopped service with no sessions. The CLI flags a lost inventory reply, and both CLI and MCP reject incomplete or malformed session lists. Discovery in a batch no longer inherits the current session. Mixed-case commands now update the default session consistently in both interfaces.

Shutdown gives an in-progress readiness check up to one second to finish before disconnecting from an attached Excel application. If a probe stays blocked or a workbook operation is active, shutdown still reports the retained connection.

The CLI first-run example opens the sample read-only by absolute path. Interactive help shows the session ID required to close it and explains when changes are discarded. The batch guide distinguishes the older save behavior through 5.24.0. It also explains why a connection failure on `session.save` stops the CLI stream before a later close.
