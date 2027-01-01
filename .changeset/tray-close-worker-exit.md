---
"excelmcp": patch
---

The CLI tray now asks before closing all sessions, including attached workbooks. A failed or unconfirmed save stops the remaining closes. Tray notifications and shutdown reports distinguish a confirmed workbook operation from an abnormal or unverified Excel exit. CLI and MCP acceptance tests now check the original Excel process as well as the close receipt.

The open tray menu keeps its order and distinguishes workbooks with identical names. A stale selection after Save As, a macro reopen or a transition out of Protected View requires a new decision. Exit also checks for newly registered workbooks and pending changes to the selection.
