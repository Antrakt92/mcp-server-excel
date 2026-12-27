# Find the first difference

## Exercise with two public workbooks

Use the [original](https://github.com/Antrakt92/mcp-server-excel/raw/refs/heads/main/docs/fork/landing/quickstart/ExcelMcp-Sample-Sales.xlsx) and [changed](https://github.com/Antrakt92/mcp-server-excel/raw/refs/heads/main/docs/fork/landing/quickstart/ExcelMcp-Sales-After.xlsx) sales examples. Use their actual local paths. For CLI options see `excelcli session compare-packages --help`.

```json
{
  "name": "file_read",
  "arguments": {
    "action": "compare-packages",
    "before_path": "C:/Examples/ExcelMcp-Sample-Sales.xlsx",
    "after_path": "C:/Examples/ExcelMcp-Sales-After.xlsx",
    "include_structure": true,
    "include_cell_changes": true
  }
}
```

1. Confirm success. With no approved parts, expect `matchesAllowlist:false`. Inspect the changed parts. Only allow parts justified in advance. A permitted sheet can still contain an unintended edit.
2. Require `cellChanges.complete:true` before using counts. Expect `rowVisibilityChanges:1`, a `rowVisibility` sample at row 8 on Sales and zero constant or formula changes. Older builds can omit the visibility fields even with complete counts. Missing means unknown. To verify direction, use the print check below with `range_address` set to `B8:D8` on each file. Require a complete scan of that row with `hiddenRows:0` before and `hiddenRows:1` after. The comparison omits cell contents. To verify the arithmetic, inspect `Sales!B6:D9` in each sample through [read-only sessions](start.md#choose-the-session). All sales add up to 350. Visible rows in the changed sample add up to 270 because row 8 contains 80. These totals are independent checks. The samples contain no subtotal formula. A changed formula cache alone would not demonstrate a formula edit.
3. For an incomplete comparison inspect the reason and coverage. When samples are truncated, use narrower reads before claiming an exact set of addresses. For XLSM include `include_vba_project:true` when needed. Keep raw source differences, designer metadata, references and protection signals distinct. A metadata change does not establish a missing password lock.

## Check the report

```json
{"name":"file_read","arguments":{"action":"audit-print","file_path":"C:/Examples/ExcelMcp-Sales-After.xlsx","sheet_name":"Sales","summary_only":true}}
```

Expect `noPrintArea` on this sample. Repeat with `range_address` set to `B6:D9`. Expect one hidden row and no visible errors in that rectangle. This second check says nothing about whether Excel will print the intended page. Inspect scope, missing caches and visible, hidden and outside errors separately. An authorized PDF export also needs actual page inspection.

For a live calculation discrepancy, compare raw value, formula, displayed text and error type. Check units, duplicates, filters, hidden rows, linked inputs and calculation mode. Same-sheet dependency traces may be incomplete. Never refresh or run macros just to diagnose an audit.
