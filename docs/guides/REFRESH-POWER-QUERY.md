# Refresh Power Query from an AI Assistant

Power Query refreshes are the single most common reason people want Excel
automation: the query logic already works, it just needs to run — on a schedule,
after a source file lands, or as part of a larger task an AI assistant is doing.

ExcelMcp refreshes Power Query by driving the **real Excel application** through
its COM API, so the Power Query engine that runs is Excel's own. Credentials,
privacy levels, native connectors, and the Data Model all behave exactly as they
do when you click **Data → Refresh All** yourself.

## What you ask for

Talk to your assistant in plain language:

> Refresh the `SalesData` query in `Q3-report.xlsx` and tell me how many rows it
> loaded.

> Open `budget.xlsx`, refresh every query, then save it.

Behind the scenes the assistant calls the `powerquery` tool. You do not need to
know the operation names — but they are useful when scripting.

## Refresh one query

=== "MCP Server"

    Use the session ID returned by a successful `file` open for the intended
    workbook. Confirm it is an authorized editing session before refreshing.

    ```text
    powerquery(action: 'refresh', workbook_session_id: '<SESSION_ID>', query_name: 'SalesData', timeout_seconds: 300)
    ```

=== "CLI"

    Verify the workbook and use the ID of its writable CLI session.

    ```powershell
    $session = Read-Host 'CLI session ID'
    if ([string]::IsNullOrWhiteSpace($session)) { throw 'Session ID required.' }
    $reply = excelcli -q powerquery refresh --session $session --query-name SalesData --timeout-seconds 300 | ConvertFrom-Json
    if ($LASTEXITCODE -ne 0 -or $reply.success -ne $true) {
        throw 'Refresh failed or is incomplete. Inspect the same session.'
    }
    $reply.data
    ```

Verify the refreshed data and save or close only when requested. A timeout
can leave Excel working. Inspect the session before retrying or closing it.

Public timeout values are always integer seconds. `refresh` defaults to a
**30-minute** data-operation timeout when its timeout is omitted or `0`. For
quick queries a smaller limit (60–120 seconds) can return control to the caller
sooner. It does not stop work already running in Excel.

## Understand timeout ownership

| Timeout | Configure it with | Applies to | Default and range |
|---|---|---|---|
| Session operation timeout | MCP `file open/create` `timeout_seconds`; CLI `session open/create --timeout-seconds` | Workbook startup and operations that do not supply a dedicated data-operation timeout, including `evaluate` and `update` with refresh disabled | 120 seconds; 10–3600 |
| Refresh/data-operation timeout | The refresh action's MCP `timeout_seconds`, CLI `--timeout-seconds`, or batch `timeoutSeconds` | Power Query `refresh` and `refresh-all`; `create`, `load-to` and `update` with refresh use the fixed 30-minute limit | Power Query omitted/`0`: 1800 seconds; explicit range 0–2147483. |

A data-operation timeout replaces the session wait for that operation.
Only `refresh` and `refresh-all` accept the Power Query timeout override.

## Refresh everything

Use `refresh-all` to refresh the loaded queries in the workbook.

```powershell
excelcli -q powerquery refresh-all --session $session
```

By default, Power Query `refresh-all` also refreshes PivotTables that depend on
successfully refreshed query loads. Each report is refreshed individually,
including reports that share a cache, and is listed as refreshed only after its
own refresh succeeds. The result
lists refreshed and failed PivotTables alongside `refreshedQueries`,
`skippedQueries`, and `failedQueries`. Set `refresh_pivot_tables=false` in MCP or
`--refresh-pivot-tables false` in the CLI to refresh queries only.

Parameter and connection-only queries are skipped because they have nothing of
their own to refresh; Excel evaluates them when the loaded queries that use
them refresh. If a query or PivotTable refresh fails, the operation continues
where possible, reports `success: false`, and the CLI exits with code 1.
Successful refreshes keep their new data. Use `workbook refresh-all` to also
refresh other workbook data connections and all PivotTables. This includes
connections excluded from Excel's Refresh All.

## Include a trace summary

Add `trace: true` to MCP `powerquery` action `refresh` or `refresh-all`, or pass
`--trace` in the CLI. The result includes a compact summary of Power Query's
activity during that refresh, including data-source time and quiet gaps. It does
not restart Excel. If no trace entries are found, get approval before changing tracing or
restarting Excel. For an authorized change use MCP
`settings` action `set-pq-tracing` and `enabled=true`, or CLI
`excelcli settings set-pq-tracing --enabled true`, then arrange a safe restart with the owner before
refreshing again. This is a per-user setting, so other Excel processes started
while it is on may also write trace files. The setting remains enabled until
you explicitly turn it off.

Keep troubleshooting scoped to one workbook session. A session can write more
than one trace file because Power Query uses helper processes. There is no need
to clear the folder: `trace: true` selects the current Excel process and refresh
time automatically. If reading the trace files fails, the refresh outcome is
unchanged; inspect `traceSummary.errorMessage` and `traceNote` separately.

For traces collected outside a refresh call, use MCP `powerquery_trace_read`
actions `list` and `summarize` or CLI `powerquerytrace list` and
`powerquerytrace summarize`. After a complete summary, pass `traceCursor` back
as `since` to read only newer entries. Query text and exception messages are omitted unless
`include_query_text: true` is explicitly requested.

The list returns up to 512 of the newest matches. `matchingFileCount` and
`totalSizeBytes` cover all matches identified by the scan. Trace commands scan
at most 10,000 files in the folder. Container host detection reads up to 50
lines or 256 Ki characters per file and 8 Mi characters across the scan.
Summaries read up to 256 matched files, 100,000 lines, or 32 Mi characters, and
skip individual lines longer than 256 Ki characters. When a limit makes the
results incomplete, `truncated` is true and the reason appears in `scanWarnings`
for a list or `findings` for a summary. An incomplete summary keeps the observed
activity and errors but omits the cursor and quiet gaps. Narrow the process or
time filter to inspect a smaller trace window.

## Test M code before you save it

In the authorized editing session, preview the M code with `evaluate`.
This executes the query, so check the source and permissions first.

```text
powerquery(action: 'evaluate', workbook_session_id: '<SESSION_ID>', m_code: '...')
```

Review the preview and any errors before creating a query. If the requested
destination is a worksheet, `create` already loads the query there.

```text
powerquery(action: 'create', workbook_session_id: '<SESSION_ID>', query_name: 'SalesData', m_code: '...')
```

For large M programs, use `m_code_file` in MCP, `--m-code-file` in the CLI, or
`mCodeFile` in batch JSON. Supply exactly one of the inline and file forms. The
file must exist and be readable; file content is resolved once by shared
dispatch.

Use `create` for a new query and `update` for one that already exists — `create`
fails with "Query 'X' already exists", and `update` fails with "not found". Run
`powerquery list` first if you are unsure.

## Verify the refresh worked

Always confirm rather than assuming:

```powershell
excelcli -q powerquery list --session $session          # load state per query
excelcli -q powerquery get-load-config --session $session --query-name SalesData
excelcli -q datamodel list-tables --session $session    # if loading to the Data Model
```

In `list` output, `IsConnectionOnly = true` means the query has **no** data
destination. A query loaded only to the Data Model is *not* connection-only.
List includes exact load mode and formula character count, without formula
previews. Use `powerquery view` (MCP: `powerquery_read` action `view`) for one
query's complete M code.
List, View, and Get Load Config share one exact worksheet/Data Model-aware
detector. If Excel cannot inspect a query, List fails instead of silently
omitting it from a successful response.

## Choose where the data lands

The load destination controls where refreshed data goes:

| Value | Result |
|---|---|
| `worksheet` | Creates an Excel Table on a worksheet (default) |
| `data-model` | Loads to Power Pivot for DAX analysis |
| `both` | Loads to the worksheet **and** Power Pivot |
| `connection-only` | Imports the query definition without loading data |

To load onto a sheet that already contains data, pass a target cell address (for
example `B5`) so ExcelMcp places the table instead of clearing the sheet. Omit it
on a populated sheet and the tool returns guidance asking for one.

## Known gotchas

**M code validation only happens on execution.** A `connection-only` query is not
validated until something runs it. Use `evaluate` to check code up front.

**Column names with hyphens, spaces, or punctuation must be quoted.**
`[Non-Recurring]` parses as `[Non] - [Recurring]` — subtraction — and fails with a
confusing "The name 'X' wasn't recognized". Write `[#"Non-Recurring"]`. The rule:
anything other than letters, digits, and underscores needs `[#"..."]`.

**Always set column types explicitly.** Include `Table.TransformColumnTypes()` in
your M code. Without it, dates can be stored as numbers and Data Model
relationships silently fail to match.

**`unload` and `delete` also remove Data Model connections**, not just the
worksheet table. `unload` keeps the query definition; `delete` removes everything.

**Refreshing Power Query also refreshes the Data Model.** Tables loaded via Power
Query auto-sync, so PivotTables connected to the Data Model update too. Worksheet
tables edited directly do *not* — see
[Query the Data Model with DAX](QUERY-DATA-MODEL-WITH-DAX.md).

**Excel dialogs.** Confirmed blocking dialogs automatically reveal the session's
Excel window and report `excelState: "dialogOpen"` in MCP `file_read` action
`list` or CLI `excelcli session list`. Ask the user to check the window and
respond there. Readable titles and message labels are included automatically in
`blockingMessage` and timeout errors; unavailable or partial reads are marked.
The refresh remains pending. The server does not identify dialog types, read
input values, answer dialogs, or change security settings.

**M code is never sent anywhere by default.** `create` and `update` preserve your M
code exactly. Only opting in to remote formatting sends it to the external
powerqueryformatter.com service, and only with explicit consent.

## Related

- [Power Query, DAX and analytics operations](../features/DATA-ANALYTICS.md)
- [Query the Data Model with DAX](QUERY-DATA-MODEL-WITH-DAX.md)
- [Build and update PivotTables with an AI assistant](AUTOMATE-PIVOTTABLES.md)
