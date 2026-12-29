---
"excelmcp": patch
---

CLI batches now reject an explicitly blank session ID before dispatch, including in streaming mode. Omit the field for commands that need no session. MCP validation now lists the applicable session parameter or explains when an action accepts no extra arguments.
