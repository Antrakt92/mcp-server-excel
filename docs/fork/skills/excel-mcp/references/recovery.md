# Recover an interrupted operation

**Example request** — The connection dropped after I added a row. Did it run twice?

Compare `controllerBuild` from list when available. Matching build versions cannot establish session continuity. On versions advertising `original_controller_id`, supply the original controller UUID on a receipt lookup. If the controller changed, the top-level result stays unknown. Optional local diagnostic history cannot establish what is now in the workbook. Older builds may lack patch tracking. Check support before sending a write.

## Before a non-repeatable operation

For `range.patch-cells`, `table.append`, `session.save` or `vba.invoke` send one batch entry with a fresh UUID alongside `command`. Retain the controller, workbook session, command, UUID and an independent precondition privately. This is a template for an authorized save only.

```json
{"name":"batch","arguments":{"action":"run","workbook_session_id":"<session>","stop_on_error":true,"commands":[{"command":"session.save","operationId":"<fresh UUID>","args":{}}]}}
```

## After a lost reply

1. Check `file_read` action `list`. A closed transport provides no session information. Reconnect in the client when possible and compare `controllerId`. A different or unverified controller cannot confirm an earlier operation. A separate CLI daemon cannot recover the MCP controller's receipt.
2. On the original controller use the original identifiers for this read. For a CLI-originated command use `excelcli -q session operation-result --session <ID> --operation-id <UUID>` against the original daemon.

```json
{"name":"file_read","arguments":{"action":"operation-result","workbook_session_id":"<session>","operation_id":"<original UUID>"}}
```

3. Check lookup success, operation identity, state and nested result separately. Direct MCP uses `command` for the tracked command when known. A lookup inside MCP batch uses `results[i].trackedCommand`. CLI uses `data.command`, `data.state` and `data.result`. Its top-level `command` identifies the lookup. Compare `data.controllerId` from CLI session lists. A stopped daemon can return `unknown` without the original command. Wait on pending work. For a blocked session inspect current readiness and the reported blocker. Leave unrecognized dialogs alone.
4. A completed receipt can omit a large result. Missing, expired, failed, partial or ambiguous results require reconciliation. Count the appended key and compare neighboring rows. For an invocation verify its intended side effects. For a save check the requested session, `saved:true` and the intended persisted state. Preserve any unsaved changes if confirmation is missing.
5. Keep the primary failure, late operation outcome, close result and observed process exit separate. Even a normal exit cannot prove a save. Never repeat an uncertain mutation just because the reply was lost. See [recovery details](https://github.com/Antrakt92/mcp-server-excel/blob/main/docs/fork/RECOVERY.md#tracked-commands-after-a-lost-reply).
