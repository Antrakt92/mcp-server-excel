---
"excelmcp": patch
---

**Save and Save As.** Excel MCP checks for cancelled saves even when Excel reports a clean workbook. CLI and MCP batches stop on a failed save command, including Save As, Save Copy As and a close that requested a save. This prevents a later close from discarding edits when a destination is refused. If an event changes the path during Save, the operation stops before closing or saving a pending sheet deletion in the source workbook. After a confirmed cancellation of the first Save As, you can retry the same destination. A late Save As request for a closed session no longer blocks another session from using the destination.

**Interrupted saves.** Excel MCP still retries transient readiness checks. Once it calls Save, a missing COM reply no longer causes a second write. Check the original session and file when the outcome is unknown, even if the category is `Busy`. An unconfirmed Save As can keep the destination reserved.

**Concurrent saves.** Excel MCP coordinates writes to the same folder across workers in one Windows session. This avoids collisions between temporary files Excel creates for different workbooks. A busy folder can delay a write by up to five seconds before the command reports `Busy`. Other folders remain independent. When a sheet move or its recovery save stops at the source, `partialState.targetSaveConfirmed` reports a confirmed write to the target in that attempt. A failed transfer reporting that confirmation stops the batch, even when the worker or controller cannot record completion. If a workbook moved in Excel, use session discovery to reconcile its location before saving the transfer.

**Save Copy As.** Excel MCP uses the workbook’s current format, including after a Save As in Excel.
