---
"excelmcp": patch
---

**Save and Save As.** Excel MCP checks for cancelled saves even when Excel reports a clean workbook. CLI and MCP batches stop on a failed save command, including Save As, Save Copy As and a close that requested a save. This prevents a later close from discarding edits when a destination is refused. After a confirmed cancellation of the first Save As, you can retry the same destination. A late Save As request for a closed session no longer blocks another session from using the destination.

**Save Copy As.** Excel MCP uses the workbook’s current format, including after a Save As in Excel.
