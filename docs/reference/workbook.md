# Workbook Lifecycle

Inspect the intended workbook's saved/read-only state, properties, and external
dependencies before changing its format or publishing output. Session lifecycle
is separate; see [session and saving guidance](behavioral-rules.md#sessions-and-failures).

Current commands and supported inputs come from CLI help or MCP tool descriptions.

## Opening a file or web address

Open accepts an absolute Windows path or a URL. Excel determines whether it can
open the supplied location and format, including text imports, templates, and
cloud workbooks. ExcelMcp does not restrict web hosts or file extensions, reject
formats Excel has opened, or remove URL parameters before opening.
Excel also decides whether a file can be opened read-only or requires a prompt;
opening does not first demand exclusive write access to the file.
An address that opens a browser page rather than the intended workbook is not
converted into a workbook link; inspect the opened workbook before editing.

Use MCP `file(action: 'open', file_path: '<url>', show: true)` or
`excelcli session open "<url>" --show` when you need to answer sign-in or
permission prompts. Web addresses do not require a visible session. Excel uses
the signed-in Office account; ExcelMcp neither supplies credentials nor bypasses
IRM/AIP restrictions. Inspect `workbook_read` action `get-info` or
`excelcli workbook get-info` for `readOnly` and the live `autoSaveOn` status before
editing. When `autoSaveOn` is true, Excel can persist changes without an explicit
save.

Excel versions without the AutoSave property report AutoSave as unavailable
(`autoSaveOn` is null or omitted), not off, in metadata and session responses.
Only known unavailable-member errors are treated this way. Other AutoSave read
or write failures remain errors.

`file_read` action `test` and `excelcli session test` report that local file
details are unavailable for URLs. Use open to check access. Test does not download the workbook or probe a local
file. Returned `exists: false`, zero size, and `isIrmProtected: false` are unknown
remote metadata, not evidence of a missing or unprotected workbook.

When the command returns a validation result, `testTimingsMs` reports measured
phases in milliseconds. `fileProbe` covers file metadata, `excelActivation` covers
COM activation and its retries, `workbookOpen` covers the native open call, and
`excelCleanup` covers the validation batch close after a successful open.
`excelFailedStartupCleanup` covers teardown on Excel's STA thread after a failed
startup with a live application. The controller reports
`controllerWorkerStartup` for launching and claiming its helper process and
`controllerWorkerRequest` for dispatch, reply, and controller bookkeeping,
including release of an empty helper. The request duration includes the worker
phases. Skipped phases are absent. Timeouts and canceled requests can return
before the native operation completes.

Opening and attaching preserve Excel's existing AutoSave setting. Responses
report its live status and warn when it is enabled. To explicitly change it:

```text
MCP: workbook(action: 'set-auto-save', workbook_session_id: sessionId, enabled: false)
CLI: excelcli workbook set-auto-save --session <session-id> --enabled false
```

Enabling AutoSave can immediately persist pending edits. Excel determines whether
the workbook supports the requested setting; unsupported or rejected changes
are errors. The result reports the confirmed `autoSaveOn` value. Turning AutoSave
off or closing without saving cannot undo edits it already saved.
Normal shutdown neither changes AutoSave nor saves or discards pending edits.

If the remote workbook is already open, use MCP `file_read` action `discover`
or CLI `excelcli session discover`, then attach using MCP `file` action `attach`
with `open_workbook_id` or CLI `excelcli session attach --workbook-id <ID>`.
Discovery does not reopen workbooks and reports `complete` plus any errors.
Newly attached workbooks remain open on service shutdown. If a workbook is
already connected to a session, attachment returns that existing session and
its established shutdown behavior applies. The CLI tray's Exit prompt applies
only to workbooks opened or created by ExcelMcp; Yes explicitly saves and closes
them (if saving fails, the error is shown and the service keeps running), No
closes saved workbooks and leaves unsaved ones open and visible without saving.
Workbooks you already closed in Excel are released first, so Exit does not
report them as errors.
Attached workbooks stay open without saving them. Explicit Close Session and Close
All Sessions still close the selected sessions, including attachments.
Attachment preserves the existing
AutoSave setting and reports it; when AutoSave is enabled, Excel may save later
edits automatically, even without an explicit save.
For remote workbooks, reported locations exclude URL credentials, query
parameters, and fragments; the original address is passed to Excel when opening.
Addresses with different values after `?` are still tracked separately,
so opening one does not prevent Excel from opening the other.
This includes personal OneDrive workbooks: Excel may report their web address
after opening them through a synced Windows path. Discovery keeps the existing
session, and attachment can reconnect to a workbook already open in Excel.
Discovery also lists workbooks in Excel processes already used by this host.
`sessionId` is included for workbooks already connected to a session; attaching
one returns that existing session. Other workbooks in the same process can be
attached separately. Commands sharing an Excel process run one at a time,
including restoration of temporary Excel settings. Workbooks in separate
processes can still be used concurrently.
Showing or hiding an Excel process through one session updates the confirmed
visibility reported for all its local connections, including owned and attached
sessions. Listing that state does not wait for a running Excel command.
Older callback observations and deferred timeout reveals cannot undo a newer
show or hide requested through another connection to that process.
Workbook IDs identify an open Excel workbook instance; a
closed and reopened workbook receives a new ID, and a complete discovery retires
any stale attached session for the closed instance.
A scan can retire only connections that existed before it began; it cannot
remove a workbook connected by a newer scan or undo a newer Save As location.
If a connection or tracked location changes during a scan, its results can be
incomplete with a request to discover again.
Discovery cannot replace a tracked location while Save As is still pending.
An overlapping reconnect request fails with a request to discover again if
Save As is pending or has changed the connection since that request began.
This also applies if Save As changes the path and then changes it back.
Ordinary commands that observe a rename in Excel also invalidate older location
results; a later scan cannot restore the old name or release the newer path.
Saving an owned workbook under a new name in Excel does not create a second
session: discovery reconciles its saved location and attachment returns its
original session.
Overlapping Save As protection also covers workbooks opened by ExcelMcp:
older discovery or reconnect results cannot replace the new location or
create another session for that workbook. Discovery rechecks the live workbook
before applying an Excel-side rename.
Reattaching an already-connected workbook also updates its tracked name and
location after Excel Save As, without requiring another discovery first.
Save As through ExcelMcp updates the attached workbook's listed name and path
immediately; resolving a location conflict does not release another session's
path reservation. If an Excel-side rename conflicts with another session's
reservation, discovery reports the conflict and keeps the live workbook's
location protected from new opens and Save As requests even after that other
reservation is released. Closing or moving the attached workbook releases
that protection.
Discovery releases cached connections and selections only when the exact Excel
process is confirmed to have exited, not merely because its window is missing.
After connection cleanup fails, discovery or shutdown can release that connection
once both its exact Excel process exit and its execution thread's exit are confirmed.

On shutdown, ExcelMcp closes only confirmed-saved workbooks it opened. Unsaved
workbooks remain open and visible; their automation connection is released
without saving or discarding. Discover and attach after restarting to continue
work. Save and close explicitly when an unattended job should leave no workbook
open. If a user or macro changes a workbook while its close is starting, Excel's
native prompt remains enabled; ExcelMcp does not choose Save or Don't Save.
A pending or cancelled close keeps the session connected.
If another workbook
remains in that Excel process, ExcelMcp leaves the process running. ExcelMcp
checks for remaining workbooks before every attempt to quit, including retries,
and restores the alert setting it changed when leaving its Excel process open.
Disconnecting from user-started Excel does not change that application's alert
setting. ExcelMcp does not automatically terminate Excel when its host exits unexpectedly, so
Excel can preserve user workbook state.
If an attached workbook still has work running, shutdown refuses to disconnect
it and keeps its session and operation status available until that work ends.
After a wait expires, inspecting a healthy attached workbook cannot clear
recovery protection while another workbook in the same connection is refreshing.
Readiness must be confirmed across that connection before ordinary commands resume.

A successful explicit save confirms Excel's saved state, not independent
server-side upload completion.
Save As, Save Copy As, export, and create continue to require Windows output paths.
With overwrite disabled, live Save As checks for an existing file again just
before calling Excel. Excel can still replace a file created between that
check and the native save. Use Save Copy As with overwrite disabled for a
same-format copy that refuses to replace a destination at publication.
Save Copy As preserves the source format. For a never-saved workbook, Excel's
actual workbook format determines the required output extension; copying does
not give the source a saved path or save its pending edits.

## Compare saved workbook packages

Use MCP `file_read` with action `compare-packages` or
`excelcli session compare-packages` to compare two saved XLSX or XLSM files
without opening them in Excel. Supply absolute paths as `before_path` and
`after_path` in MCP, or `--before-path` and `--after-path` in the CLI.
The comparison hashes uncompressed ZIP part bytes, so a different compression
level or ZIP timestamp alone does not show up as a workbook part change.

Pass exact, case-sensitive package part names in MCP `allowed_parts` or repeat
CLI `--allow-part` for each name. Omit the list to allow zero changes. Read
`matchesAllowlist` to decide whether the result meets the policy. A completed
comparison returns added, removed and changed entries even on a policy
mismatch. The report contains part names and hashes. For a scope such as
VBA project bytes, allow only the exact VBA part name and check that it
appears as changed. File comparison alone cannot establish VBA compatibility,
Excel calculation results, or rendering. The comparator caps each ZIP at
256 MiB and 8,192 parts. Split, encrypted and ZIP64 archives are rejected.

For large reports, request 1 to 1,024 entries per page with MCP
`change_limit` (CLI `--change-limit`, batch `changeLimit`). The default is
1,024. Start at offset zero. While `nextChangeOffset` is present, pass it as
`change_offset` (CLI `--change-offset`, batch `changeOffset`). Each request
reopens both files. Use the same unchanged inputs and options throughout.
Before combining pages, require the same nonempty `comparisonFingerprint`
on every page. Discard the pages and restart on a mismatch. This fingerprint
covers the ordered uncompressed part names and content hashes on both sides
and the exact allowlist. It ignores ZIP compression and optional report settings.
The caller performs this check. The server does not retain a snapshot.
The exact part names are ordered ordinally. `changesTruncated` means the
current page alone omits differences, including earlier pages. Always check
`totalChanges`, `unexpectedChanges` and `matchesAllowlist` across the whole
comparison. Even an empty page can accompany a failed allowlist check.

To locate changes after an Excel save, set MCP `include_cell_changes` to
`true`, pass CLI `--include-cell-changes`, or use batch `includeCellChanges`.
The optional `cellChanges` report compares saved cells by worksheet name
and address. It counts differences in constants, formulas, cached results
and styles separately. A formula can change while its cached result stays
the same. Excel can also refresh a cache without changing the formula.
The report omits cell values and formula text. It never recalculates.
Only common worksheets contribute cell counts. Matching uses exact tab names.
Values use their saved types and text, resolving shared string indexes.
Styles compare direct cell formats, excluding conditional formatting, theme
rendering and rich text runs. Cache differences count only where both cells
contain formulas.

Shared formulas are compared at their member addresses. Group numbers can
change without changing a formula. Ordinary relative A1 references are compared
as offsets, preserving absolute references and quoted text. Sparse groups can
contain overrides. For ambiguous syntax the comparison requires the same
source and origin, so moving a master can report a conservative difference.

On a complete comparison, `brokenReferenceFormulasBefore` and
`brokenReferenceFormulasAfter` count stored cell formulas containing a
`#REF!` token on matched worksheets, including hidden sheets and cells
outside the print area. A shared or array master counts once. Quoted text
and cached errors do not count. These totals describe each file independently.
The independent `brokenReferenceSamplesBefore` and `brokenReferenceSamplesAfter`
lists return up to 128 worksheet names and addresses per input, without formulas.
Check `brokenReferenceSamplesBeforeTruncated` and `brokenReferenceSamplesAfterTruncated`.
Equal counts can refer to different addresses. Inspect the formula differences
and use Excel to confirm the effect on calculations.

For array formulas, the top-left formula and its rectangle apply to every
member address. A changed formula or extent can therefore count multiple
addresses. A changed result within the same array counts as a cache change.
Missing member cells have no saved cache. This comparison does not recalculate
the array. Overlapping arrays or a second formula inside an array stop the scan.

**Check `cellChanges.complete` first.** On an incomplete scan, `unsupported` is
true. The report discards partial change counts and samples. Zeroes in that
case cannot establish that the sheets match. `matchedSheets` counts common
worksheets once both layouts are known. `comparedSheets` counts pairs checked
in full before the first failure. A scan that stops before matching may omit
`matchedSheets`. If only `truncated` is true, the 128-entry sample is shortened
and the totals are still valid.

For example, `reasonCode: sharedFormula`, `side: after`,
`part: xl/worksheets/sheet2.xml`, `comparedSheets: 1` and `matchedSheets: 3`
mean that the scanner could not resolve a shared formula group in the second input after
one successful pair. The formula itself may be unchanged. The diagnostic uses
a ZIP part name when available and excludes XML text and parser messages.

| Example reason codes | What to check |
| --- | --- |
| `sharedFormula`, `arrayFormula`, `dataTableFormula`, `unsupportedFormula` | Invalid shared or array groups, or unsupported formula representations |
| `invalidCellAddress`, `invalidRow`, `duplicateCell`, `invalidStyleIndex`, `invalidSharedStringIndex` | Saved record addresses, flags and lookup tables |
| `xmlReadFailure`, `alternateContent`, `unsupportedLayout`, `unsupportedRelationship`, `unsupportedWorksheet` | XML reader limits, invalid XML, relationships or unsupported markup in the indicated part |
| `metadataLimit`, `xmlByteLimit`, `recordLimit` | Metadata limits, 64 MiB of expanded worksheet and shared string XML, or 1,000,000 combined rows, cells and shared strings per input. Each sheet together with the shared string table is limited to 500,000 records. Missing array members count as cells. |
| `arrayFormulaLimit` | More than 500,000 array member addresses on one sheet or 1,000,000 in one input |

`rowVisibilityChanges` counts changes to saved row `hidden` flags. A
`rowVisibility` sample gives the row number. On ordinary sheets, an omitted
flag and explicit false are equivalent. If either sheet has a hidden default,
an explicit override is distinguished from omission. `defaultRowVisibilityChanges`
counts changes to `sheetFormatPr.zeroHeight` once per worksheet. These
observations describe saved flags only. Added and removed rows describe
physical row records and can overlap with visibility changes. A renamed
sheet can appear as a removal and an addition. These differences do not
establish who edited a workbook or how. `matchesAllowlist` still checks every
changed part, even if the cell scan stops early or reports no differences.

Set MCP `include_structure` to `true`, or add CLI `--include-structure`, for
structural diagnostics. Batch arguments use `includeStructure`.
The accompanying `assetPayloads` counts ActiveX binaries and media separately.
Matching uses uncompressed bytes with duplicate counts, regardless of filename.
For example, renumbering two identical images keeps both matches. A replacement
counts as one removed payload and one added payload. These counts include
unreferenced files and cannot establish correct placement or control behavior.

The optional
`structure` contains before/after manifests with saved tab positions, sheet
names, `sheetId`, relationship IDs, part names, sheet types and `CodeName`.
Defined names include their zero-based `localSheetId` and resolved sheet scope.
Their formulas and cell values are excluded. Relationship records identify each
owner and resolved internal target, including missing owners or targets.
A fragment-only internal hyperlink has `localAnchor: true`. Its target
is omitted and contributes no package path to the relationship graph.
External target URLs are excluded and never opened.

`parentStyleMappings` pairs named parent styles using their names and definition
fingerprints, including referenced fonts, fills, borders and number formats.
It reports changed, added, removed and ambiguous definitions. A match describes
the inspected definitions and cannot establish rendered equivalence or approve
rewriting style indices. `unreachableParts` lists non-relationship parts that
cannot be reached through internal relationships from the package root.
Reachability alone cannot establish whether deleting a part is safe.

Structural diagnostics leave `matchesAllowlist` based on the exact byte changes.
They inspect saved metadata and do not predict what a future Excel save will
rewrite. Structural metadata is capped at 2 MiB per part, 16 MiB per input,
64 XML levels and 4,096 records per collection. The structure report is capped
at 4 MiB. Sheet properties are read as a stream without loading cell data.
Unsupported or ambiguous structural metadata and exceeded limits return errors.
Omit the option for the existing hash-only comparison.

Set MCP `include_vba_project` to `true` or pass CLI `--include-vba-project`
to compare the VBA project identified by the saved workbook's internal
relationship. Batch arguments use `includeVbaProject`. The separate
`vbaProject` result shows changed module source, module metadata, caches,
and designer streams. It reports whether serialized reference records and
protection metadata changed without exposing their values.
`protectionMetadataScope` is `serializedOnly`. Excel can rewrite these bytes
when saving. A change alone cannot establish that the protection settings
changed. Verify the intended protection on a fresh open in Excel. Designer stream
changes show a change in stored bytes. Check the form in Excel to establish
appearance or behavior.

For each changed `module-source` pair, `vbaProject.sourceDifferences` adds a
description alongside the strict `changes` list. Match entries by module
`name`. Added and removed modules have no pair. The report omits source text,
control names and attribute values.

- `textChange` compares lines outside recognized VBA attributes. It reports
  `unchanged`, `identifierCaseOnly` or `changed`. The case check is conservative.
  String literals, comments and line endings are compared exactly. Ambiguous
  lines such as bracket expressions can return `changed` even for case edits.
- `attributesChanged` and `changedAttributes` flag `VB_Base`, `VB_Control` and
  `other` independently of text edits. For matching `VB_Control` records,
  `controlChange: secondFieldOnly` means only the numeric second field differs.
  Other control record changes, including a different name or type, report
  `changed`. Check designer streams separately.
- `baseChange` is `guidOnly` when a single canonical `VB_Base` record changes
  only the GUID in `"0{GUID}"`. Other base edits report `changed`.
- `controlOrderChange` adds `orderOnly` or `orderAndSecondField` to an existing
  `controlChange: changed` result for a verified permutation of uniquely named
  five-field records. The latter also has numeric second-field edits. Missing,
  ambiguous or renamed controls, type changes and sets over 4,096 records
  receive no order label. These labels apply to the attributes independently
  of any edits to the module text.
- Cache differences remain under `module-cache` and `performance-cache` in
  `changes`. These labels describe saved representations. They cannot establish
  who changed the workbook or whether its behavior stayed the same.

The report distinguishes no linked project, identical project bytes, a completed
comparison, and unavailable inspection. Inspection is capped at 8 MiB per
VBA part and 512 changed items. Unsupported records and size limits
leave the outer ZIP comparison intact. Both reports remain useful when
`matchesAllowlist` is true. VBA project data is read without starting Excel or
running macros. The comparison does not change either saved file.

### Check a copy before publishing it

For an XLSX or XLSM copy, set `package_check` on MCP `workbook` action
`save-copy-as`, or pass `--package-check` JSON to
`excelcli workbook save-copy-as`. Use `packageCheck` in batch arguments.
The object takes an absolute `baselinePath` to a saved file of the same format
and an explicit `allowedParts` array. Use a baseline Excel can share for read
access and a separate output path. An empty array requires all parts to match.

Excel saves a temporary candidate next to the requested destination. MCP
checks its parts and publishes the verified candidate only when every observed
difference is allowed. A policy refusal returns `filePublished: false` with
the complete `packageComparison` and leaves the destination intact. With
`overwrite` disabled, a different process that creates the destination first
keeps its file. If the staged file cannot be locked, the error reports the
unpublished staging path for inspection.

For a VBA edit in a standard XLSM, an allowlist containing only
`xl/vbaProject.bin` permits changes to that part. Check that it appears as
`changed` in `packageComparison`. Excel can rewrite other parts during a
save and those differences cause a refusal. This checks package bytes. VBA
references, signatures, and behavior inside a changed project need their own
verification. If the client loses the response, inspect the destination and
session before retrying.

## Metadata and document properties

Use built-in properties for existing document metadata and custom properties
for workbook-specific information. Custom properties can be removed; built-in
ones are maintained by Excel. Avoid putting private paths, credentials, or
connection strings in published properties.

MCP `workbook_read` actions `list-document-properties` / `get-document-property`
and `excelcli workbook list-document-properties` / `get-document-property`
return `valueAvailable` and `valueError` for each property. Excel raises an error
for some undefined built-in values, but does not distinguish those from a failed
`Value` getter. Such a property retains its name, scope, and type, with
`valueAvailable: false`, a null value, and the native error in `valueError`.
This is uncertainty, not proof of absence. Successfully read values, including
empty strings, have `valueAvailable: true` and no value error. Other unexpected
native errors still fail the operation.

Use MCP `workbook_read` action `inspect` or `excelcli workbook inspect` for a
bounded workbook overview. It returns worksheet visibility and used-range
geometry, table locations, and visible user-defined names, with per-section
counts and omitted-item counts. `sheet_name` narrows worksheet and table
metadata; the named-range section remains workbook-wide. Hidden worksheets are
reported, not skipped. The operation reads through Excel and does not change the
workbook or its view.

### Map an Excel application

Start with `workbook_read` and a live session. Use `workbook inspect --include-application true`
in the CLI or `includeApplication` in a batch.

```json
{"action":"inspect","workbook_session_id":"<session>","include_application":true,"include_defined_names":false,"include_tables":false,"max_items":100}
```

This includes inventory counts, workbook structure protection, worksheet code names
and protection, top-level shapes and simple OnAction targets. A macro name alone
does not identify the owning workbook or prove that a click works. Group members,
form designer controls and macro arguments are not enumerated. ActiveX controls
report an unknown binding and `activeXEventsNotInspected` because their events
use sheet code. Form Control drop-downs report `dropDownActionsNotInspected`
and an unknown binding, including user-created lists. The VBA section
lists accessible components (including forms) and single-line procedure declarations.
An event-like name is not proof of registration. Check `applicationMap.vbaStatus`
and `applicationMap.limitations` before using empty lists. Locked or inaccessible
projects are never unlocked. No VBA source is returned by the map.

Before editing worksheet VBA, find the tab by `name` in `applicationMap.worksheets`
and use its `codeName` as the module name. A tab named `Sheet1` can belong to
module `Sheet2`. Check the mapping again after copying a sheet to another workbook.
A new workbook can have blank code names until Excel loads the VBA project.
If you plan to edit a trusted XLSM copy, use `vba_read.list` and inspect again.
Excel can create an empty VBA project during this step, so skip it for inspection
alone. If the mapping is still unclear, stop before writing.

Each collection is bounded by `max_items` (default 50, maximum 100). Shape and
procedure limits apply across the selected scope. The VBA scan reads at most
20,000 lines. Select one sheet to narrow shape results. VBA is workbook-wide.
Use `vba_read.list` for full accessible module details. Disable defined names
to avoid their expressions and leave preview off to avoid returning cell content.

With `include_preview`, `sheet_name` and a range, `previewReferences` reports
explicit cross-sheet A1 anchors found in preview formulas. It does not expand ranges,
resolve names, follow indirect references or generate a complete dependency graph.
The source address belongs to the preview sheet. Use `range_read.trace-precedents`
for Excel's same-sheet trace.

Cell previews are optional. Set `include_preview=true` and provide `sheet_name`;
optionally set `range_address` to limit the source range. Without it, the
preview starts at the top-left of Excel's UsedRange. The preview reads at most
10 rows by 10 columns, and reports omitted rows and columns. `max_cell_characters`
and `max_preview_characters` further bound text in returned values and formulas.
Row and column limits are applied before reading cell contents; text limits are
applied to the response. For example:

```text
MCP: workbook_read(action: 'inspect', workbook_session_id: sessionId,
     sheet_name: 'Summary', include_preview: true, range_address: 'A1:F100',
     max_preview_rows: 5, max_preview_columns: 6)
CLI: excelcli -q workbook inspect --session <session-id> --sheet-name Summary
     --include-preview true --range-address A1:F100 --max-preview-rows 5
     --max-preview-columns 6
```

Excel reports an empty worksheet's UsedRange as `$A$1`. Its preview contains a
null value and an empty formula; the returned address does not mean the cell is
populated.

If Excel cannot read a protected or otherwise inaccessible range, the operation
reports an error rather than presenting it as empty.

## Document Inspector

Use MCP `workbook` action `inspect-document` or
`excelcli workbook inspect-document --session <session-id>` to run Excel's
available Document Inspector modules. Unlike `inspect`, which summarizes
workbook contents, this checks categories of hidden information.

Each returned inspector includes its one-based `index`, exact localized `name`,
native `statusCode`, stable `status` (`ok`, `issue-found`, `error`, or `unknown`),
and localized `results` text. Findings do not mean inspection failed. Native
errors, unknown status codes, or no available modules are reported as failures.
Completed checks remain in the result when another module reports an error.

Inspection does not request removals or save the workbook. However, Excel's
native inspector modules can mark a saved workbook as having unsaved changes,
even when they report no findings. The response includes `savedBefore` and
`savedAfter`; ExcelMcp does not reset that flag to hide the change. For this
reason, MCP exposes inspection through `workbook`, not the read-only
`workbook_read` tool. Inspection still supports read-only workbooks.

This is not a full privacy audit or a guarantee that sensitive information is
absent. Excel exposes only some built-in modules and installed custom inspectors.
Comments/revisions and document properties are not included in this collection.
Module availability and names depend on the installed Excel version and language;
do not assume a particular category always has the same index.

To request removal, use `fix-document-inspector` with both the returned index and
the exact name, including any ampersands:

```text
MCP: workbook(action: 'fix-document-inspector', workbook_session_id: sessionId,
     inspector_index: selected.index, inspector_name: selected.name)
CLI: excelcli workbook fix-document-inspector --session <session-id>
     --inspector-index <returned-index> --inspector-name "<returned-name>"
```

The index and name must still match the live collection. Read-only or
structure/window-protected workbooks are rejected before removal.

**Removal is category-wide, not item-by-item.** For example, fixing hidden
worksheets can delete the hidden worksheets and all their data and affect
formulas referring to them. Request it only when that entire removal is intended.
There is no tool-level undo. The action does not save automatically, although
existing Excel AutoSave can persist changes independently. Save explicitly to
keep changes.

The response includes the native `fix` outcome and a new `inspection` of the
selected module. Success requires a successful fix and no remaining findings.
An error does not promise rollback: changes may already have occurred. Inspect
the workbook's current state before deciding whether another action is needed.
The server does not display its own confirmation dialog.

## Save and publish

Opening or creating a workbook requires a confirmed Excel process ID and start
time for safe readiness checks and cleanup. Startup retries a temporary capture
failure. If the identity remains unavailable, it reports an error before opening
or creating the workbook rather than returning a session that cannot save or close.

Inspect `readOnly` with MCP `workbook_read` action `get-info` or
`excelcli workbook get-info` before editing. Protected workbooks require visible
authentication; Excel decides editing rights. Do not change protection to work
around a genuine permission restriction.

Workbook-changing actions reject read-only access before editing. Inspection,
window controls, calculation other than workbook precision changes, and authorized
Save As/copy/export remain available. MCP `calculation_mode` action `set-precision`
and `excelcli calculation set-precision` require editing rights.
Excel still enforces permissions on outputs.

Writes change the open workbook, not necessarily the saved file. Saving a
read-only workbook or a save cancelled by Excel returns an error. A failed save
leaves the session open and any unsaved changes available for inspection; do not
assume they were persisted or automatically discard them.

Successful saving confirms Excel's saved state, not completion of OneDrive
synchronization or upload to SharePoint.

Saving, Save As, and explicit closing check Excel's live refresh readiness.
A running refresh, open modal dialog, busy Excel instance, or unconfirmed status returns a `Busy`
error without saving or discarding edits. The session remains open. Wait for
Excel to finish, check `canClose` through MCP `file_read` action `list` or
`excelcli session list`, inspect the refreshed values, then retry. A zero
`activeOperations` count alone is not proof that Excel is idle.

Readiness inspection waits at most 200 milliseconds, even when its Excel scan
has started. An unfinished scan remains owned and reports an unconfirmed state;
later listings reuse its result. This does not save or close the workbook.

Normal close checks readiness again on Excel's STA at the shutdown transition.
If a refresh starts after the initial check, close reports `Busy` without
cancelling the work queue or retiring the session, so it can be used and retried.
When `save=true`, saving may already have completed before this late refusal;
that save is not rolled back.

Graceful shutdown closes saved workbooks opened by ExcelMcp. Unsaved
workbooks are normally left open and visible. A busy Excel instance, a dialog,
or an operation that outlasts the shutdown wait can leave a worker holding its
workbook. Check the shutdown report and the service status before reconnecting.

The MCP server logs shutdown warnings. `excelcli service stop` returns them in
`data.shutdownWarning`, and the CLI tray records them on Exit next to the private
tracking file as `<pipe-hash>.json.shutdown.txt`. The tray can exit before a
notification is visible. You do not need to dismiss a report to reconnect.

A warning can also concern an Excel process that has already exited.
`ExcelExitAbnormal` indicates a nonzero exit code and `ExcelExitUnverified`
means that the exit code could not be verified. Use the process number and
start time to identify the affected instance. Check the saved file before
continuing and avoid automatically repeating a confirmed save.

Once shutdown
has started, the service accepts only `service` commands. Simultaneous shutdown
requests wait for the first one and do not repeat it. Shutdown never force-stops
Excel. Use `excelcli session discover` and `excelcli session attach` from a new
service to continue with a reported workbook, or close that Excel copy yourself.
This does not protect against externally killing the service or Excel.

If the service has already exited, `excelcli service stop` does not terminate
Excel left behind. Both stop and `excelcli service status` report
`retainedExcelProcessCount` and `retainedExcelProcesses`. Each entry includes
`processId`, UTC `startTime`, and `workbookState: "unknown"`. A zero session count
describes the current service, not every open workbook. Process identity alone
does not establish that a workbook is empty, saved, or safe to close.

MCP `file_read` actions `list` and `discover` and CLI `session list` and
`session discover` report the current `controllerId` (under `data` in the CLI).
Compare it across calls to detect a controller change even when both lists
are empty. A stopped CLI daemon has no controller ID. If the ID changed or
is unavailable, verify the intended workbook and pending work before
continuing. A controller ID grants no access to a workbook.

A new service can start while these older Excel copies remain open. Their
records survive repeated service restarts, but the new service does not attach
to their workbooks automatically. Run `excelcli session discover`, check
`complete` and `errors`, then use `excelcli session attach --workbook-id <ID>`
for the intended workbook. Inspect its current contents before deciding what
to do. Discovery can be incomplete or unavailable; that is not evidence of an
empty Excel copy. Ending Excel can lose unsaved work. There is no forced
cleanup step in this recovery path.

Development builds use a separate force-stop policy: they stop only this
worktree's CLI background services without requesting graceful shutdown or
saving workbooks. Unsaved development-session work may be lost. They do not
terminate Excel, MCP, foreground CLI commands, or other worktrees' services.

The same session listing exposes `excelState`, `operationPending`, and
`blockingReason`. A confirmed blocking dialog reports `dialogOpen` and
automatically reveals the session's Excel window. Ask the user to check the
window and respond there. Readable dialog titles and message labels are included
automatically in `blockingMessage`; unreadable or partial text is marked.
The operation remains pending; the server never identifies the dialog type,
reads input values, answers, or dismisses the dialog. After responding,
check readiness and refreshed data before saving.

If an executing operation reaches the session's operation timeout while a dialog
is detected, its error reports that a dialog was open instead of only suggesting
a longer timeout. Readable dialog text is included automatically. Timeout recovery retains the
session and unsaved workbook and requests visibility for its owned Excel window.
Busy errors during execution and commands refused after an expired wait also
include the title and readable message when a blocking dialog is confirmed.
The original error and existing timeout remain unchanged; an unreadable message
is reported explicitly, and Windows' stored title is used when available.
It does not save, close, terminate, or roll back the operation. Session listing
checks window ownership and reads available dialog labels without queuing Excel COM work.
The operation may still be running. CLI `session list` and MCP `file_read`
action `list` include `operation` with `state`, `command`, `startedAtUtc`, `elapsedSeconds`,
`waitExpired`, `executionPending`, `errorMessage`, and `windowReveal`.
Reveal outcomes distinguish `alreadyVisible`, `shown`, `showRequested`, and
`unavailable`; a request is not confirmation that Excel became visible.
Late completion or failure remains visible until new work starts. New work,
saving, and closing are refused while execution or readiness remains unresolved.
Once the original callback and cleanup have returned and Excel is ready, the
same session can be reused. These rules also apply to startup waits; an expired
open, create, or test wait reports the retained session ID.

`startedAtUtc` identifies the reported operation's start time. Status reads do
not wait for workbook-location bookkeeping or remove dead sessions. A status
read may report the last recorded path until a later workbook operation
reconciles a completed Save As. Concurrent readiness checks can return an
unknown state rather than waiting for each other.
Opening or testing the same workbook can clear its old reservation once its
recorded Excel process has exited and the existing cleanup safeguards permit it.

After a waiting limit expires, check this same session instead of automatically
repeating the command. `activeOperations` counts requests still being handled;
it can be zero while `operation.executionPending` is true because Excel is
still completing the earlier request. `busy` is not proof of a refresh or a
permanent failure. A confirmed `refreshing` state means wait for the refresh.
An unknown state means readiness has not been established. Once the operation
ends, inspect its recorded outcome and the actual workbook data before
continuing; the operation status does not contain the original result.
If status itself cannot answer, do not assume Excel has stopped or discard its
work. CLI service status still reports recorded older Excel copies when they
can be checked, and reports a separate `retainedExcelError` if they cannot.

Save the current workbook in place with `excelcli session save -s <sessionId>`
or MCP `file(action: 'save', workbook_session_id: sessionId)`. Saving after an
expired wait remains a caller decision, not automatic recovery.

A successful `session.save` response must include `saved: true`. If that
confirmation is missing or contradicts the session being saved, the CLI and
MCP report `InvalidResponse` with an unknown outcome. A batch stops even if
`stop_on_error` is off. Check the original session before closing or retrying.

If a save returns `partialState.save`, `hasUnsavedChanges: true` means Excel
still reports changes in the open workbook. `false` means Excel shows no
pending edits but did not confirm the requested write. A save handler can
cancel a save on an already clean workbook. A `null` flag means Excel's
final state could not be confirmed. In both the `false` and `null` cases,
the outcome is `unknown`. A failed save with `partialState.save` always stops
the batch. This includes a successful disk write followed by new unsaved edits.
`excelReportedSaveSucceeded`
records what the target workbook's `AfterSave` event reported during the call,
including a save from a nested Excel callback. `true` records a success report,
`false` records an unsuccessful report with no observed success, and `null`
means no result was observed. After a successful event or a normal return from
Save, a failure to read the saved state does not trigger a repeat write. Check
the actual saved file before retrying when its contents matter. A successful
response with `saved: true` requires a clean workbook and a positive save
event. With Excel events already disabled, a change from dirty to clean can
also confirm the save. An unchanged clean flag alone cannot.

Power BI/MSOLAP (OLAP) connections always refresh synchronously. Their unsupported
background setting is reported as false; enabling it is rejected before changing
other properties. An empty last-refresh date is reported as unknown, not as proof
of a completed query.

Choose the output according to the task. Saving under a new name changes the
active workbook's path; saving a same-format copy leaves the active workbook
unchanged. PDF/XPS output is a published view, not an editable workbook.

Saved `.xlsx`, `.xlsm`, `.xlsb`, and `.xls` workbooks can be reopened with
`file(action: 'open', file_path: ...)` (MCP) or `excelcli session open <FILE>` (CLI).

With `workbook save-as` in the CLI or `workbook` action `save-as` in MCP,
overwriting the current path needs a successful `AfterSave` event.
A `Workbook_BeforeSave` handler can cancel the request while the path and
`Saved` flag stay unchanged. Disabling events also prevents confirmation
when overwriting the current path.

A failed Save As stops the batch, even when the destination is rejected
before Excel writes the file. If Excel still reports unsaved
changes, look for `partialState.save.hasUnsavedChanges` set to `true`.
When the location or a clean save cannot be confirmed, `partialState.outcome`
can be `unknown` and the response can omit `partialState.save`.
Use CLI `session discover` or MCP `file_read` action
`discover` to check `location` and `saved` for the open workbook. Inspect the
destination file before retrying.

Replacing an output needs authorization. A format conversion can remove
features: saving a macro-enabled workbook as `.xlsx` removes its VBA content.
Inspect the result and active path before continuing work.

For unattended exports, avoid opening viewers or modal previews. Configure
the [print layout](worksheet.md#styling-and-outlines) before publishing.

## External Excel links

Discover the actual linked sources before refreshing them. A refresh can change
calculated results; it is not merely inspecting the workbook.

Breaking a link permanently replaces linked formulas with their current values.
Do it only when that change is intended, and inspect the resulting values before
saving. There is no tool-level undo. Closing without saving loses all earlier
unsaved work too.

Printing and print preview are not exposed: a default printer can produce
physical output, and modal preview can block unattended sessions.

## Check a report before printing

Run this against a saved local XLSX or XLSM. No Excel session is required.

```powershell
excelcli session audit-print --file-path C:\Reports\Book.xlsm --sheet-name Summary
```

In MCP use `file_read` with `action: "audit-print"`, `file_path` and optional
`sheet_name`. Omit the sheet to check visible worksheets. To replace the saved
print area with an A1 rectangle, supply both the sheet and `range_address`
(CLI `--range-address A1:H50`).

Use `--summary-only` (MCP `summary_only: true`, batch `summaryOnly: true`) to scan
the same scope with empty `cells` arrays. Intentional omission does not set
`truncated`. Omit the option for the original detail mode.

Array formulas count each selected result cell, even when only the top-left
cell stores a formula and that cell falls outside the selection. Missing
members count as missing caches. An invalid or conflicting array extent
(`arrayFormula`) or exceeding 500,000 members per sheet or 1,000,000 per
audit across intersecting arrays makes coverage incomplete. Overlap checks also
limit the sum of all array widths on one sheet to 1,000,000 columns. The limit
code is `arrayFormulaLimit`.

Read these fields at both workbook and sheet level.

- `scanComplete` indicates coverage of the selected cells and their visibility.
  Unresolved formula references and the detail limit do not reduce coverage.
  If a sheet hides rows by default, select a range whose rows explicitly
  set visibility. Rows without that information can cause `defaultHiddenRows`
  unless all their selected columns are known to be hidden.
- `printAreaStatus` is `visibleErrors` if a visible saved error was found,
  `unknown` if coverage is incomplete or a visible formula lacks a cached result,
  otherwise `noVisibleErrors`. Hidden and outside errors have separate counts.
  The workbook uses the same priority across sheets.
- `complete` retains the diagnostic completeness check for the requested mode.
  A visible error can be fully reported. Conversely, an unresolved reference
  can leave the scan complete but the diagnostics incomplete.
- `reasonCodes` lists distinct causes of incomplete diagnostics. Scope and
  coverage codes are `noVisibleWorksheets`, `hiddenSheet`, `noPrintArea`,
  `unsupportedPrintArea`, `defaultHiddenRows`, `alternateMarkup`,
  `missingCellAddress`, `missingSheetData`, `arrayFormula`, `arrayFormulaLimit`
  and `dataTableFormula`. A What-If Data Table that intersects the requested
  cells makes `scanComplete` false, even when its anchor lies outside the
  range. The same applies if its extent cannot be determined. Further codes are
  `unresolvedReference`, `sharedGroupLimit`, `missingErrorCache` and
  `detailsTruncated`. The latter means the detail limit was reached.

Check each sheet's `scope`. A missing or unsupported print
area cannot certify a clean report. Saved areas must use absolute A1 references.

Inspect each sheet's `visibleErrors`, `hiddenErrors`, `unknownVisibilityErrors`
and `outsideErrors` separately. For example, when a worksheet hides rows
by default and a row has no explicit visibility, an error in that row has
`visibilityKnown: false` unless its column is known to be hidden.
An explicit range does not depend on resolving the saved print area. `missingCaches` counts formulas without a
stored result. A stored result can be stale. This command never recalculates
or returns formula text or cell values. `directSheetReference` describes
sheet-qualified A1 references, including those from shared formula definitions.
It does not trace indirect dependencies. A null result means unknown.
A `brokenReferenceToken` reason means the scanner found a literal `#REF!`
in a formula outside quoted text or structured selectors. Check the sheet's
`brokenReferenceCells` count and the `hasBrokenReferenceToken` flag in cell
details. A formula can contain a broken reference in an unused branch even
when its saved result shows no error. Shared members inherit their master's
token flag when their group is valid.

Detail stops at 1,024 cells across the report. When `truncated` is true the
counts still cover the scope.

### Check a saved report before exporting

`cacheEvidence: "savedOnly"` means the audit inspected the results stored in
the file. Even a complete scan with zero errors cannot establish freshness.
`udfVerification: "notPerformed"` means the audit never runs user-defined
functions. If required functions are unavailable, leave recalculation unverified.

For each worksheet, `sharedFormulaGroups` counts shared formula groups touching
the selected scope. Inspect the reason codes for missing or duplicate masters,
invalid ranges and members outside their declared rectangle. A positive
`sparseSharedFormulaGroups` count alone can reflect legitimate overrides.
Inspect those cells before changing the group in Excel.

For example, after a tank reading changes, recalculate the affected ranges
in dependency order from volumes through allocations to totals and recipient
sheets. Check the results against an independent calculation. Restore the
original calculation settings, save the requested changes and, if a baseline is
available, compare the saved packages before reopening for PDF export.

### Verify PDF pagination in Excel

Open a dedicated hidden session with `file` action `open` and `read_only: true`.
Keep macros disabled. Use `workbook` action `export-print-areas` with
`workbook_session_id`, `sheet_name`, `target_path` and optional `area_indices`.
For one PDF in a specific sheet order, replace `sheet_name` and `area_indices`
with `sheet_names`, a string containing a JSON array such as
`["Summary", "Receiver B", "Receiver A"]`. Supply 1 to 32 unique
visible sheets with configured print areas. Excel renders each sheet separately,
so printed page numbers can restart. Check the ordered `sheets` results and the
total `pageCount`. Close with `save: false` even if export fails.

```powershell
excelcli session open C:\Reports\Book.xlsm --read-only
# Substitute the session ID returned above.
excelcli workbook export-print-areas --session <id> --sheet-name Summary --area-indices "1,3" --target-path C:\Reports\Preview.pdf
excelcli session close --session <id>
```

Use a new PDF path in an existing directory. In single-sheet mode select unique, one-based areas
on one visible worksheet. Omit the indices to print all configured areas on
that sheet. Excel prints in area order and can repeat print titles. Compare
`pageCount` from the generated PDF with the expected number of pages, which
can differ from the area count. Pagination depends on the local printer and
page setup. The PDF contains report data. The command leaves the session open
and does not save the workbook.
