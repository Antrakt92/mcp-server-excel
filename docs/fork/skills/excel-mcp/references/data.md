# Prove a single report refreshed

**Example request** — Update the Orders query and confirm the monthly summary.

## Trace the data first

Inspect `powerquery_read` actions `list` and `get-load-config`, the destination table, downstream measures, query dependencies and PivotTable caches. Record independent controls for the intended period, keys, row counts, duplicates, unmatched joins and totals. An inspection alone grants no permission to contact a source.

Use this MCP preflight only when a table is being proposed on an existing sheet. Confirm `safeToCreate` and `effectiveRange` before any authorized creation. A single-cell address can expand to neighboring data.

```json
{"name":"table_read","arguments":{"action":"preflight","workbook_session_id":"<session>","sheet_name":"Input","table_name":"Orders","range_address":"A1:C3","has_headers":true}}
```

For imports keep identifiers like `001` as text. Use `literal_text:true` for text-bearing input, pass numbers and Booleans as typed JSON and verify raw types and formula masks. Keep credentials and connection strings out of shared output.

## Refresh only the approved scope

For a single loaded query use `powerquery` action `refresh` with `query_name`, or `excelcli powerquery refresh --session <ID> --query-name Orders`. Creating or editing M can trigger evaluation, and enabling connections can start other loads. Inspect dependencies before running anything. Leave remote formatting, privacy and trust settings unchanged.

Check `hasErrors`, `loadedToSheet`, `worksheetRowsLoaded` and `modelRowsLoaded` for the applicable destinations. Missing counts remain unknown. For legacy QueryTables use `querytable_read` action `get-refresh-status` with the sheet and query table name. For OLEDB or ODBC use `connection_read` action `get-refresh-status`. Idle status alone cannot prove freshness.

## Prove the report

Reconcile loaded keys, types and period totals. Check the model measure, PivotTable, filters and displayed report separately where applicable. A shared cache may affect other reports. If only some loads succeeded, identify the mixed state before saving or retrying. Never refresh the entire workbook to resolve an uncertain single-query result.
