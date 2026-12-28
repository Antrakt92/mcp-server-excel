# Getting started

The [fork setup guide](https://github.com/Antrakt92/mcp-server-excel#connect-an-mcp-client) covers the Windows downloads and connection. If the user already has a configured client, inspect its tools before installing or changing anything.

## First check

Send this MCP call once. In the CLI use `excelcli -q session list`.

```json
{"name":"file_read","arguments":{"action":"list"}}
```

Check CLI exit status and JSON `success`. Direct MCP returns `controllerId`. CLI puts it in `data.controllerId`. When available, check `controllerBuild` on the same response. It identifies the answering host. Two hosts can use the same build and still own different sessions. For portable installs use the [installation check](https://github.com/Antrakt92/mcp-server-excel/blob/main/docs/fork/DOCTOR.md) to compare both executables before reconnecting. A cold CLI list can report `data.daemonState:"stopped"` and an empty list without a controller. List again after the first authorized open or create and record the serving controller before a write. An empty successful list on a running controller means it holds no sessions. Another application or a CLI daemon can still own the workbook. If the tool is missing, check registration. If the channel closed, use [recovery](recovery.md).

## Count objects without returning values

If `workbook_read` action `inspect` advertises `include_inventory`, set it to
`true` and turn off `include_sheets`, `include_tables`, `include_defined_names`
and `include_preview` for counts alone. Workbook totals include worksheet,
connection and query counts. An unavailable query count is unknown. Sheet totals
include tables, shapes and embedded charts. Shapes can include the charts.
Use `sheet_name` to narrow the sheet scope. In the `inventory` object check `truncated` and
`inspectedWorksheetCount` before treating totals as complete. Older builds
can return bounded sheet and table listings instead.

## Choose the session

- **Saved comparison or print check.** Go straight to the [two-file exercise](audit.md). No open or attach is necessary.
- **Closed file, native inspection.** Confirm availability. Use the example below or `excelcli session open <FILE> --read-only`. Require `auditOnly:true`. Opening macros and link updates are disabled. Excel can still calculate on open. The session refuses agent edits, refresh, explicit calculation, VBA execution and saving.
- **Currently open workbook.** Use MCP `file_read` action `discover` or CLI `session discover` only when needed. Check errors and `complete`. Match the precise workbook, process and unsaved state. Reuse an authorized session on this controller. For authorized attachment, pass the discovered `workbookId` to MCP `file` action `attach` as `open_workbook_id`. Attachment has no enforced read-only flag. Restrict an audit to non-mutating reads and leave the window, visibility and unsaved edits alone.
- **Authorized edits.** Confirm the intended writable target separately. Check `workbook_read` action `get-info` for identity, read-only status and AutoSave. Unknown AutoSave may allow persistence. Closing without saving cannot undo an automatic save. Keep Office trust and security settings unchanged.

```json
{"name":"file","arguments":{"action":"open","file_path":"C:/Examples/ExcelMcp-Sample-Sales.xlsx","read_only":true}}
```

Use the returned session ID for `worksheet_read` action `list`, then read the smallest relevant rectangle. For an unchanged audit that you opened, verify close readiness and absence of pending work or interactive edits. Close it with MCP `file` action `close` and `save:false`, or `excelcli session close --session <ID>`. Check the actual release of the session. A close can discard unsaved changes.
