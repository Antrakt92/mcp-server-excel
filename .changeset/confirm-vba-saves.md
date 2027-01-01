---
"excelmcp": patch
---

**Save and Save As.** Excel MCP checks for cancelled saves even when Excel reports a clean workbook. CLI and MCP batches stop on a failed save command, including Save As, Save Copy As and a close that requested a save. This prevents a later close from discarding edits when a destination is refused. After a confirmed cancellation of the first Save As, you can retry the same destination.

**Save Copy As.** Excel MCP uses the workbook’s current format, including after a Save As in Excel.
