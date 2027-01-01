---
"excelmcp": patch
---

**Session recovery.** When a busy controller has a control pipe but no CLI startup marker, `session list` and `service status` wait within their normal deadline. A busy endpoint no longer looks like a stopped service with no sessions. The CLI flags a lost inventory reply, and both CLI and MCP reject incomplete or malformed session lists. Discovery in a batch no longer inherits the current session. Mixed-case commands now update the default session consistently in both interfaces.

Shutdown gives an in-progress readiness check up to one second to finish before disconnecting from an attached Excel application. If a probe stays blocked or a workbook operation is active, shutdown still reports the retained connection. The worker checks current dialog and refresh status before disconnecting. A completed refresh no longer keeps the worker open because of stale status. A dialog detected before shutdown starts keeps the worker available for reconnection. If a dialog appears during teardown, check the shutdown warning and the workbook in Excel. The explicit response includes available dialog details. Automatic shutdown reports omit the dialog text.

If close has already used the full wait for Excel to exit, a later shutdown checks the same process again and promptly reports any unconfirmed exit. It leaves the process running for inspection.

The CLI first-run example opens the sample read-only by absolute path. Interactive help shows the session ID required to close it and explains when changes are discarded. The batch guide distinguishes the older save behavior through 5.24.0. It also explains why a connection failure on `session.save` stops the CLI stream before a later close.
