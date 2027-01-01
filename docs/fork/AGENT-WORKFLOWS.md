# Agent workflows

These workflows describe the development branch. Discover the running tool
schema or CLI help before using an option with an older installed release.

For a worked example, open the [optional Excel MCP skill](skills/excel-mcp/SKILL.md).
It contains six short guides you can use independently of your client.

## Observe an Excel window

Use `window_read` with `get-context` for passive inspection. Use `window` with
`get-view` for scroll and selection details when activating the target is acceptable.
For visible VBA panels, see [form capture](../reference/screenshot.md#actions).
The [isolated UI scenarios](ISOLATED-EXCEL-UI.md) are developer tests on synthetic
workbooks. They do not give an agent arbitrary input access to user windows.

## Development build identity

Before source validation, identify the checkout, branch/base and uncommitted
changes. Build the affected product and test projects together from that checkout
and execute its outputs; verification through an installed CLI wrapper or MCP
connection is separate evidence. Confirm the actual launcher and worker paths
before attributing results to the candidate.

After source or commit changes, rebuild the matching product/test closure before
interpreting worker identity failures. A pre-commit build can embed the previous
Git revision, and a worker rebuilt during testing can have a different Service
module version ID (MVID). Preserve build identity checks; do not copy individual
DLLs or weaken validation to hide a mismatch. Do not overlap builds or native
test runs against the same output tree.

## Preview a conditional edit

On a build advertising `range_read` action `preview-patch` (CLI `range preview-patch`),
supply the same sheet and patch options as `patch-cells`. Check `success` and then
`canApply`. One conflict blocks the entire proposal. An empty `wouldWriteAddresses`
with no conflicts means all requests are no-ops. The preview does not test native
setters, reserve cells or alter workbook data. Never send a patch as a fallback
for an unavailable preview. A separately authorized `range.patch-cells` rechecks
all expectations before writing. Inspect confirmed, conflicting and unconfirmed
addresses after an error. Reconcile actual cell contents before further writes.

## Persistent inspection

For an extended inspection, open with MCP `file` action `open` and
`read_only:true`, or CLI `session open <FILE> --read-only`. Batch JSON uses
`readOnly:true`. Reuse the returned session; do not reopen it for each read.

The response and session list report `auditOnly:true`. Excel opens the file
read-only with opening macros and external-link updates disabled. The Service
refuses workbook mutations, explicit calculation, macro execution, security
changes and saving before dispatching them to Excel. Close an unchanged owned
audit with `save:false`. Explicit close discards unsaved interactive edits; resolve
their owner and handover/save policy first if they appeared. Editing requires a separately authorized normal
session after the audit session closes.

This is a restriction on the agent API, not a lock against interactive Excel
edits or a guarantee that Excel never calculates during opening. The audit flag
survives native Save As and path reconciliation. Normal shutdown preserves
unsaved interactive edits through the ordinary handover policy; it does not
save or discard them automatically.

## MCP batch

The `batch` tool, action `run`, accepts entries with `command`, optional
`sessionId`, and `args` in Service camelCase. For example, `session.open` uses
`args.readOnly:true`, while `range.get-values-page` uses `args.pageRows`.
These are different from individual MCP tool inputs such as `read_only`.
A successful open/create/attach can supply the default session for later entries;
only that session identifier is carried forward, not other result values.

Portable fork releases have supported MCP batch since 3.5.0. Use
`stop_on_error: true` for dependent commands. Through 5.24.0, an ordinary
save rejection can otherwise let a later close discard your work. Check
the save result and session state before sending a separate close.

The [current batch rules](../reference/workflows.md#cli-batch-jobs) also
stop on failed saves, partial transfers and uncertain Excel completion.
Completed edits remain applied.

## Interrupted work

After a long pause or chat handoff, check the existing connection with
MCP `file_read` action `list`. Compare `controllerId` when available. A closed
transport gives no session result. Reconnect before checking again. If the
controller changed, use [connection recovery](RECOVERY.md#when-an-mcp-connection-closes)
before using an old session or repeating work.

Cancellation and timeout stop the caller's wait. Inspect the selected session's
pending operation and late outcome before issuing another request. Do not retry
a mutation merely because its response was interrupted. Recovery and attachment
retain the workbook's actual state; see [recovery](RECOVERY.md).

## VBA project passwords

The `unlock-project` and `verify-password` actions in fork 4.0.0 require an
interactive desktop, a normal writable session opened by this host, printable
ASCII input, and the recognized English native password-dialog signature.
Audit, read-only and attached sessions are refused. Unknown dialog signatures
fail closed. Use the release verification receipt for the tested native scope.

Use MCP `vba` with action `unlock-project` to open current-session project
access using a known password. `verify-password` requires a real locked-project
challenge; accepted input also opens current-session access. An already
accessible project returns `passwordVerified:null` from unlocking; verification
instead returns `Prerequisite` without reopening it. A recognized wrong
password returns `passwordVerified:false` from verification and a `Permissions`
error from unlocking. Unknown outcomes remain errors, not guessed mismatches.
Neither action removes protection, saves, or automatically closes/reopens the
workbook. Cancellation does not undo access already granted by Excel.

All three password actions, including `protect-project`, accept passwords
through MCP tool inputs or CLI batch JSON on stdin only. Use
`excelcli batch --input -` or omit `--input`; the entry's `args.password` carries
the exact value and its top-level `sessionId` selects the workbook. Direct
password flags and CLI batch input files are refused before connecting; a mixed
file batch runs no commands. Preserve spaces, quotes and backslashes with a
JSON serializer, and keep passwords out of arguments, files and logs.

`protect-project` configures the viewing lock on an accessible project. To
establish persisted locking, explicitly save, close and freshly reopen when
authorized, then inspect `vba.status` for `Locked`. Unlocking an editor session
does not verify how Excel will serialize protection after a later edit and save.
When the saved viewing lock is a requirement, apply `protect-project` before
saving the edited project and verify `Locked` after a fresh reopen. A byte change
in package comparison's protection metadata cannot establish the viewing lock
on its own. See
[project protection and authentication](../features/AUTOMATION-ADVANCED.md#project-password-protection)
for result and cleanup details.

## Rename a VBA component

Use MCP `vba` with action `rename-component`, `module_name` and `new_name`.
In CLI use `vba rename-component --module-name <current> --new-name <new>`.
Use an owned, writable workbook and an accessible VBA project in Design mode.
For a worksheet, pass its CodeName. The returned `worksheetCodeName` and
`worksheetName` identify the observed CodeName and visible tab.

Review callers and controls before renaming. A source search for the old
name followed by a period can find qualified references to check. The rename
does not rewrite references, compile, or save the workbook. Inspect the result
and save explicitly when ready.

## VBA source and function results

Read a module with `vba_read` action `view` before a full replacement. Pass its
returned `sourceHash` as `expected_source_hash` to `vba` action `replace-module`,
with `module_name` and the new `vba_code` or `vba_code_file`. CLI uses
`vba replace-module --expected-source-hash` and `--vba-code-file`.

When the tool can isolate a single supported procedure body, it retains the
declaration and closing line. Unchanged source is left in place. Structural
edits and modules with conditional directives use the full rewrite. Its
result warns when a rewrite can discard assigned shortcuts or other macro
options, even if source verification fails. Prefer `replace-procedure` when
editing an individual procedure.

VBA import, module replacement and procedure replacement accept one space
inserted by the editor after a comma in code, such as `Cells(1,field)` becoming
`Cells(1, field)`. Strings, comments and bracketed expressions remain strict.
Lines with a hash sign in the code portion stay conservative. Use the actual
source hash from Excel for the next edit.

If source read-back differs after a VBA edit, inspect `partialState.firstDifferentLine`
and `partialState.mismatchKind`. The line number is relative to the supplied
module or procedure after input normalization. `codeSpacing` identifies spacing
differences outside protected VBA text. `sourceChanged` means the difference
could not be classified as code spacing. The error does not roll back the edit.
If Excel is still available, read the edited module and use its current
fingerprint before retrying.
Use absolute Windows input file paths in MCP, including in batch entries.
The CLI resolves relative input file paths against its working directory.

A stale fingerprint refuses the edit before deletion. When editing several
components, read each fingerprint immediately before writing that component.
The VBA editor can change identifier casing in nearby modules after an edit.
Successful edits read back the stored source. A failed edit reports its phase, observed module
identity, fingerprint and line count when available, plus independent read-back
errors. It does not automatically remove a created module or restore old code.
Inspect that state before explicitly authorizing a recovery replacement.

For a procedure edit, use `vba_read` action `read` by name. Keep the original
`sourceHash` and compute `end = startLine + totalLineCount`. If `hasMore` is true,
start at `cursor = nextStartLine`. While `cursor < end`, read the same module
by line range only with `start_line = cursor` and `line_count = min(500, end - cursor)`.
Advance by `returnedLineCount`. Stop and recheck the procedure if a page falls
short. Each range has its own `hasMore` and hash. Use the original procedure
hash for replacement. After a failed edit inspect the observed state before
retrying. Reinserting a procedure can reset shortcuts and other macro options.

For a function result, use `vba` action `invoke`; the existing `run` action
continues to discard return values. `arguments` accepts typed objects with
`type` set to `string`, `number`, `boolean`, `null` or `missing`, and a scalar
`value` where required. At most 30 arguments are supported. The result reports
`returnKind` and either `value` or rectangular `values`. Macro execution still
requires the existing security approval; invoking does not enable macros.
Returned arrays are limited to 10,000 elements and results have a conservative
4 MiB transport budget. If return conversion is refused, execution has already
completed: inspect its workbook effects before considering another invocation.

When `invoke` succeeds with `returnKind: "null"`, Excel supplied no usable
scalar. This covers a Sub, a Variant containing Empty or Null, and worksheet
module functions whose side effects ran even though `Application.Run` supplied
no value. If a worksheet function's result matters, call an explicit Function
in a standard VBA module that forwards the arguments and returns the worksheet
function's value. Choose that entry point before invocation. After a null
return, verify the expected workbook effect before deciding whether to run
anything again.

If a client presents `arguments[].value` as string-only, use the
[MCP batch route](../reference/workflows.md#mcp-batch) to preserve scalar types.

## Bounded workbook reads

When cells are adjacent, request one rectangle such as `A1:A20` with
`range_read(action="get-values")`. A batch can reduce client round trips for
scattered addresses, but Excel still has to read each requested range.

Use `range_read` action `get-used-range-info` for native bounds without values;
formatting-only cells can inflate UsedRange. Fix a rectangular scope and call
`get-values-page` with zero-based `row_offset`/`column_offset` and at most 10,000
`page_rows * page_columns`. Follow the returned next offsets until `hasMore` is
false. Separate calls are not snapshot isolation. CLI options use hyphens; batch
JSON uses camelCase.

Eager value/formula reads cap geometry at 1,000,000 cells, and all value/formula
responses have a conservative 4 MiB transport budget. Long text can require much
smaller ranges. Oversized reads fail without returning truncated values; reduce
the explicit scope instead of retrying the same request. Native arrays are read
in tiles of at most 1,000 cells. Reads preserve cached results without requesting
calculation. Excel errors retain canonical representation and actual cell
addresses; ordinary numeric constants matching COM error codes remain numbers.

When developing error handling, preserve both numeric constants and formula
results that match COM error codes. Confirm native cell error identity before
assigning an error name, diagnostics or a blocked-spill state; numeric equality
alone is insufficient. Cover affected scalar/grid reads, formula traces and spill
inspection with focused real-Excel regressions containing both numeric collisions
and actual errors. This is a development invariant, not proof that an untested
caller already satisfies it.

For a cell that shows hashes in print, compare `range_read inspect-cells`
(`value`, `displayedText`) with `range_format_read get-format-summary`
(`numberFormat`, `columnWidth`, `wrapText`, `shrinkToFit`) on the same cell.
`columnWidth` is in Excel character units. Confirm the final appearance in a
PDF or print preview.

`drawing_read list-objects` can identify ActiveX worksheet shapes by name and
geometry under `kind: "Other"`. It provides shape text where available. ActiveX
captions and `PrintObject` are outside this inventory. Verify control captions
from supported saved control metadata and verify print visibility in the output.

Use `range_format_read` action `get-format-summary` for aggregate stored,
displayed or both views, including mixed fields. It is not a per-cell histogram;
detailed `get-format` permits at most 10,000 cells.

## Formula preflight and workbook identity

Use MCP `range_read` action `validate-formulas`, CLI `range validate-formulas`
or batch `range.validate-formulas` for [formula preflight](../reference/range.md#formula-preflight).
Read `validationScope` and `unverifiedChecks`. These checks do not compile
Excel formulas, establish function/UDF availability, resolve names or external
workbooks, detect circular references, or approve overwriting existing cells.
An explicit target must resolve to an existing sheet and valid write geometry.
Validation does not evaluate formulas, write scratch cells or request calculation.
Use a disposable fixture and the required calculation dependencies for actual
formula acceptance; a successful preflight alone is insufficient.

Workbook ownership follows physical file identity, including supported Windows
junctions and hard links. Opening an alias does not create a second independent
session. Use the returned session identity, and inspect its current path after
Save As. Native alias regressions were verified on NTFS; other filesystem and
network configurations need their own acceptance checks.
