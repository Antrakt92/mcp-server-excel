---
"excelmcp": patch
---

CLI batches now reject an explicitly blank session ID before dispatch, including in streaming mode. This covers the batch default (--session or -s) and individual command overrides. Omit the option or field when no session is needed. MCP validation now lists the applicable session parameter or explains when an action accepts no extra arguments.
