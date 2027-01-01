# Choosing an Excel workflow

These are alternatives, not steps to run on every workbook. Read only the
guide needed for an unresolved decision.

| Need | Surface |
|------|---------|
| Existing cell values or formulas | [Ranges](range.md); no query/model setup |
| Direct CSV or legacy HTML import | [QueryTables](querytable.md) |
| Modern imports or stored transformations | [Power Query](powerquery.md) |
| Aggregation over loaded model data | [Data Model/DAX](datamodel.md) |
| Cross-table filtering | [Model relationships](datamodel.md); load tables first |
| Interactive summary | [PivotTables](pivottable.md); model setup only when needed |
| A chart following PivotTable fields/filters | [Live PivotCharts](chart.md), not a chart of displayed cells |
| Requested report layout | [Optional formatting](report-formatting.md) |

## CLI batch jobs

Both entry points can run a known sequence in one call: MCP uses `batch`
with action `run`; CLI uses `excelcli batch`. Commands run one at a time,
not all-or-nothing. Batches do not roll back after failure; individual commands
can save or discard edits.
If an Excel request times out, is cancelled or reports unknown completion,
the batch stops. The CLI can continue after a failed `service.status` or
`service.ping` diagnostic unless you set `--stop-on-error`.

For dependent steps, set `stop_on_error: true` in MCP or `--stop-on-error`
in the CLI. Check the save result and session state before sending a
separate close. Even a confirmed disk write can leave new unsaved edits.

**Portable fork through 5.24.0.** Without that option, an ordinary
rejection of `workbook.save-as` can be followed by a close that discards edits.

**Current source.** A failed `session.save`, `session.close` with `save:true`,
`workbook.save-as` or `workbook.save-copy-as` stops the batch, even if the
destination was rejected before Excel wrote anything. Failures with
`partialState.save` or `partialState.targetSaveConfirmed: true` also stop
it. Other input errors, such as misspelled commands, still require the
stop option.

### MCP batch

Call `batch` with the same command entries as the CLI. Top-level MCP inputs
are `commands`, optional `workbook_session_id`, and `stop_on_error` (default
false). Nested entries retain CLI batch names: `command`, `sessionId`, and
`args`, with camelCase argument keys rather than MCP snake_case inputs.
Only commands exposed by MCP tools are accepted; service lifecycle commands
and nested batches are rejected.
Each tool's action description supplies its batch command pattern, for example
`worksheetstyle.{action}`; replace `{action}` with the selected action.
Parameter descriptions supply exact `Batch args key` names, including manual
file actions: `open_workbook_id` becomes `args.workbookId`, not
`args.openWorkbookId`. A session-binding `workbook_session_id` becomes the
entry's `sessionId`, outside `args`. The optional `workbook_session_id` in
`powerquery_trace_read` is a trace filter instead: use `args.workbookSessionId`
for `powerquerytrace.list` and `powerquerytrace.summarize`. An entry's `sessionId`
does not filter those operations.
For example, with an existing session and a Sales sheet:

```json
{
  "action": "run",
  "workbook_session_id": "<session-id>",
  "stop_on_error": true,
  "commands": [
    {"command":"range.get-values","args":{"sheetName":"Sales","rangeAddress":"A1:B2"}},
    {"command":"sheet.list"}
  ]
}
```

An entry's `sessionId` overrides the default. Without a default, a successful
`session.open`, `session.create`, or `session.attach` supplies it for later
commands. Closing the default session clears it. Other returned values are
not substituted into later inputs.

The server's `vba` schema accepts native JSON values in `arguments[].value`.
If a client presents that field as string-only, do not quote numbers or Booleans
to satisfy it. Use `batch` action `run` with the same `workbook_session_id` and
an entry such as:

```json
{"command":"vba.invoke","args":{"procedureName":"ScalarProbe","arguments":[{"type":"number","value":2.5},{"type":"boolean","value":false}]}}
```

Nested batch arguments use camelCase; the direct `vba` tool uses
`procedure_name`. This preserves scalar types without changing macro security
or Core validation.

The reply contains `results`, `totalCount`, `executedCount`, and `stoppedEarly`.
Each result retains the normal MCP JSON fields plus `index` (zero-based) and
`command`. File/session results use `workbook_session_id`, including successful
open/create/attach/save results; session capture happens before that conversion.
Any failed entry sets the overall `success:false` and MCP error
flag, even if later commands succeed. Check individual results and the number
processed. Cancellation stops further commands; inspect session state before
continuing. A batch never automatically undoes, saves, closes, or changes
calculation mode. Excel AutoSave can still persist edits.
Batch screenshots return JSON data, not native image content; use
`screenshot` separately when an image is needed.

### CLI batch

The executable provides the discovery path without a skill or external guide:

```cli
excelcli.exe --help
excelcli.exe list-actions range
excelcli.exe batch --help
excelcli.exe range set-values --help
```

`list-actions <command>` returns only the exact action names as compact JSON,
without starting the service or connecting to Excel. Omit `<command>` to list
the workbook command categories and their actions. Use action-specific help for
inputs and defaults; category-only help includes options for directly callable
actions.
Reuse help already read for the same CLI version unless a detail is unresolved.

Batch help includes runnable PowerShell examples, input fields, session rules,
and result checks. Action-specific help maps its CLI flags to the exact
batch argument names. For example, `--sheet-name` maps to `sheetName`, and
`--range-address` maps to `rangeAddress`.
The entry's `sessionId` stays outside `args`. Arrays and objects are supplied
directly as JSON values, not strings containing JSON.

Batch input accepts a JSON array or one command per line.
VBA `protect-project`, `unlock-project`, and `verify-password` are stdin-only
CLI actions: direct options are unavailable, and any file batch containing one
is refused before its first command runs. Send these entries through
`excelcli batch --input -` or omit `--input`. Put `password` inside `args` and
`sessionId` outside it; serialize the exact password without trimming it or
putting it in process arguments, files or logs. MCP `vba` accepts the same
actions through its tool inputs. See
[VBA project passwords](../fork/AGENT-WORKFLOWS.md#vba-project-passwords).

Other actions also accept `--input <file>`. Omitting `--input` or passing
`--input -` reads stdin. Use UTF-8 JSON for both files and redirected stdin.
A single leading UTF-8 BOM is optional. Files also support UTF-16 and UTF-32
with a BOM. Invalid encoding stops the batch before any commands run.
A shell wrapper may transcode the stream.
If you must send the JSON through a legacy PowerShell wrapper whose encoding
you do not control, escape non-ASCII characters in the serialized JSON.

This PowerShell check needs no workbook:

```cli
@'
[
  {"command":"diag.ping"},
  {"command":"diag.echo","args":{"message":"hello"}}
]
'@ | excelcli.exe batch --stop-on-error
```

For dependent commands chosen from earlier results, use
`excelcli -q batch --stream` with a caller that keeps the process running.
Incremental mode accepts stdin only (`--input -` is also allowed), consumes one
complete NDJSON object per line, and flushes each result before reading the next
command. JSON arrays and multiline objects are not stream entries. Closing stdin
ends the client but does not save or close workbook sessions. A failed initial
connection produces an indexed error. The next valid line retries the
connection only if the [batch rules](#cli-batch-jobs) allow processing to
continue. For example, in current source a connection failure on
`session.save` stops the stream even without `--stop-on-error`. Check the
operation before retrying a write.

An unrecognized space-separated command such as `diag ping` is rejected, with
the verified dotted spelling suggested when available. It is not automatically
corrected or executed. Invalid argument errors retain the accepted names and
point to action help; malformed input errors point to batch help.

Commands still run one at a time through the same execution path as individual
CLI calls. Standard output contains only the JSON result lines and is flushed
after each command. Standard error shows when each command starts, completes,
or fails, including in quiet mode. A started line is not proof of completion.
If a wait expires, inspect the session's eventual state rather than
automatically repeating writes or assuming earlier changes were undone.

Batch commands use the same group and action names as the CLI
(`group.action`, for example `worksheetstyle.set-tab-color`). Arguments use
camel-case names, not CLI flags; for example, `--timeout-seconds` becomes
`timeoutSeconds`. Check every NDJSON success
flag, the exit status, and expected command count. Use `--stop-on-error` to
stop at the first failed item. The stop rules above apply even without that
flag. If the CLI cannot connect to the daemon, affected items carry their
original indexes and
`partialState.outcome: "not-dispatched"`. Without `--stop-on-error`, independent
diagnostic reads such as `session.list` can still run. Keep save/close outside
the batch.

### Reading results

Individual CLI operations and batch items use the same JSON object:

```json
{"command":"range.get-values","success":true,"durationMs":12,"data":{"sheetName":"Sales","rangeAddress":"$A$1:$B$1","rowCount":1,"columnCount":2,"values":[[false,0]],"cellErrors":[]}}
```

Batch items add a zero-based `index` that matches the original input. There is
no `commandSummary` or nested `result` wrapper. Business fields are under
`data`; an operation without returned data can omit it. Read `success` and the
process exit code: delivery alone does not establish that the operation worked.
Failures exit nonzero and put the explanation under `error.message`, with
`error.category`, the original cause and session details when available.
Warnings and `partialState` are outside `data` and cannot be hidden by choosing
fields. Cancellation does not undo earlier changes.

`durationMs` measures the operation through its returned outcome, including
validation and, for individual commands, connection/startup. It excludes writing
the output. Batch timing excludes shared startup and earlier items. A feature's
own `data.durationMs` remains separate because it can measure different work.

MCP keeps its existing business-object result rather than the CLI outer object;
its actual tool error flag reports failures, and text and structured results
agree.

Results keep every array position in its original order, including empty arrays. Warnings,
cell errors, skipped reasons, partial results, inspection limits, dimensions,
and continuation details remain visible. Exact cell reads never shorten a
requested grid. General result-field selection is not supported.

For a scalar read, such as a chart axis number-format string, the complete
value is under CLI `data` or MCP `result`.

MCP screenshots return the native
image with its actual format and captured bounds; CLI `--output` still writes
the complete image. Capture limits and warnings remain visible.

Reads return full business data, except `powerquery.list` omits formula previews.
Use `powerquery view` (MCP: `powerquery_read` action `view`) for full M code. Use existing
bounded reads such as `workbook.inspect` and existing paging options when less
data is needed.

Operation output is JSON even without `--quiet` or redirection. Diagnostics go
to standard error; help and version output remain human-readable. Scripts using
the previous output must change root business-field lookups to `data`, batch
`result` lookups to `data`, and root error-text lookups to `error.message`.

### Running a batch job

MCP batch entries require absolute Windows paths for code, data, and formula
input files. CLI batch entries resolve relative input paths against the CLI's
working directory. ExcelMCP checks the file when that command runs.

This example assumes authorized edits and save/close of a workbook opened
exclusively for the job. `$path` is the supplied path, `Sales` already exists,
and target cells have been inspected. `commands.json` is a job-owned file.
For a reused session, report partial work without discarding earlier edits.

```cli
$path = [IO.Path]::GetFullPath($path)
$listed = excelcli -q session list | ConvertFrom-Json
if ($LASTEXITCODE -ne 0) { throw "Cannot inspect existing sessions." }
if ($listed.data.sessions | Where-Object { $_.filePath -eq $path }) {
    throw "Reuse the existing session; this job must not discard its unsaved work."
}

@'
[
  {"command":"range.set-values","args":{"sheetName":"Sales","rangeAddress":"A1:B2","values":[["Product","Amount"],["Widget",1250]]}},
  {"command":"range.set-number-format","args":{"sheetName":"Sales","rangeAddress":"B2","formatCode":"$#,##0.00"}}
]
'@ | Set-Content commands.json -Encoding utf8

$opened = excelcli -q session open $path | ConvertFrom-Json
if ($LASTEXITCODE -ne 0 -or -not $opened.data.sessionId) { throw "Open failed; inspect session state." }
$sessionId = $opened.data.sessionId
$save = $false
$jobError = $null
try {
    $output = @(excelcli -q batch --session $sessionId --input commands.json --stop-on-error)
    $exit = $LASTEXITCODE
    $results = @($output | ConvertFrom-Json)
    if ($exit -ne 0 -or $results.Count -ne 2 -or ($results | Where-Object { -not $_.success })) {
        throw "Batch failed; this job will close without saving. Results: $($output -join ' ')"
    }
    $save = $true
}
catch {
    $jobError = $_
    throw
}
finally {
    try {
        $listed = excelcli -q session list | ConvertFrom-Json
        if ($LASTEXITCODE -ne 0) { throw "Cannot inspect cleanup state." }
        $owned = $listed.data.sessions | Where-Object { $_.sessionId -eq $sessionId }
        if (-not $owned -or -not $owned.canClose) { throw "Session missing or busy; inspect before shutdown." }
        $close = @('-q', 'session', 'close', '--session', $sessionId)
        if ($save) { $close += '--save' }
        excelcli @close
        if ($LASTEXITCODE -ne 0) { throw "Close failed; inspect the surviving session." }
    }
    catch {
        if ($jobError) {
            Write-Error "Cleanup also failed after $($jobError.Exception.Message): $_" -ErrorAction Continue
        }
        else { throw }
    }
}
```

Normal daemon shutdown leaves unsaved workbooks open and visible without saving
or discarding; it is not failure cleanup.
Report cleanup failures rather than killing Excel or claiming rollback.
See [recovery](behavioral-rules.md#sessions-and-failures).
