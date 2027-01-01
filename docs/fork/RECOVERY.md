# Verify, upgrade and recover

Use packages from [this fork's releases](https://github.com/Antrakt92/mcp-server-excel/releases). Download the MCP or CLI ZIP together with `SHA256SUMS`, `RELEASE-MANIFEST.json` and `VERIFICATION-RESULTS.json` from the **same release**.

## Verify a download

Run `Get-FileHash <downloaded-file> -Algorithm SHA256` for the ZIP, manifest and verification receipt, and compare each full value with its matching filename in `SHA256SUMS`. Check the manifest's version, upstream base and source revision before extracting. Match the verification receipt's source revision and executable hashes to the manifest and the extracted executables; see [release verification](OVERVIEW.md#distribution). Hashes verify that your download matches the publisher's release; they do not independently establish publisher trust or workbook correctness.

Extract into a new version-specific directory. Do not overwrite a running executable. Keep the previous verified package until the new version has passed the checks relevant to your work.

For a paired CLI and MCP installation, run the [read-only installation check](DOCTOR.md)
against the staged directory before switching clients.

## Switch versions

1. Inspect active work and the intended Excel windows. Decide whether to save changes explicitly; shutdown is not permission to save or discard them.
2. Check for other clients before retiring an old host. Even an empty session list can belong to a connected chat. Finish or hand over its work, then disconnect through that client. CLI service controls affect a separate controller.
3. Point the client configuration or command to the new extracted executable. Restart or reconnect that connection.
4. Check the new executable's version/help and MCP initialization through the intended client. A changed path or hash alone does not prove the client activated the new process.
5. Discover/list the intended workbook and inspect its state before continuing. Avoid opening another copy of a workbook already available to attach.

To roll back, repeat these steps with the previous verified release. Preserve workbook state first. Switching binaries cannot undo workbook edits.

### CLI daemons from earlier versions

The default CLI daemon pipe now includes the Windows session. A daemon already
running on the earlier per-user default keeps its pipe and workbook sessions.
Use the previous CLI to finish that work, or temporarily point the new CLI to
the old pipe from the same Windows session.

```powershell
$sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
$env:EXCELMCP_CLI_PIPE = "excelmcp-cli-$sid"
excelcli service status
```

After finishing or handing over that daemon's work, clear
`EXCELMCP_CLI_PIPE` to use the new default. Explicit pipe names still require
the client and daemon to share a Windows session. Use distinct override names
when running custom daemons in separate sessions.

## Migrate automation from fork 2.5.4

Fork 3.0.0 uses upstream 2.6.0 and requires CLI consumer changes:

- Read returned values from `data` and failure details from `error`; the common envelope also includes `command`, `success` and `durationMs`. Batch entries retain their `index`.
- Replace `--sheet` and `--range` with `--sheet-name` and `--range-address`. Remove obsolete result-field selection from saved requests; current action help is authoritative.
- Check formula preflight `validationScope` and `unverifiedChecks`; `isValid` does not prove Excel compilation, UDF availability or safe overwriting.
- Rediscover MCP tools after reconnecting. Tool results retain JSON text and structured content; do not infer success from transport delivery alone.
- Normal opens disable VBA macros. The explicit enable-macros approval and saved-workbook reopening gate applies to both `vba run` and `vba invoke`; audit sessions cannot enable or execute macros.

Finish or explicitly hand over current workbook work with the old version before switching. Test migrated automation on synthetic data before using operational workbooks. See [agent workflows](AGENT-WORKFLOWS.md) for current inspection and VBA limits. Older verification records describe their own release only.

## When an MCP connection closes

First check whether the client exposes the Excel MCP tools. If it does not,
check that the server is enabled in the client's settings and inspect the
client's startup log. An absent tool list provides no result from Excel.
Verify server initialization and tool discovery on a fresh connection before
opening a workbook.

`Transport closed` means the client lost its connection to that server.
The message alone gives no outcome for the last operation. If the client can
reconnect the server, use that control. Otherwise start a fresh client session
with the configured server. Verify that `file_read list` answers on the new
connection. A successful response confirms that connection, and its session
list describes only the current controller.

Compare `controllerId` from `list` or `discover` with the last result from the
same client. It identifies one controller lifetime. A change means the old
session list and operation history belong to a different controller. If
either ID is absent, continuity is unknown. A matching ID alone cannot
confirm ownership, completion or a saved workbook. Never use it as a
session ID. An empty list in another chat or CLI says nothing about the
outcome of a previous command.

If the server exits before initialization, check its exit code and stderr in
the MCP client. The server reports a short failure marker on stderr when it
can, without putting configuration values in the marker. To record ordinary
shutdown reasons too, see [stdio diagnostics](OVERVIEW.md#stdio-diagnostics).

For a local desktop workbook, rediscover the open book before opening its
saved file again. Use MCP `file_read discover` on a working connection, or the
CLI if that is an appropriate entry point for the workbook:

```powershell
excelcli -q session discover
```

For the CLI, inspect `success`, `data.complete`, and `data.errors`. A successful
command can return incomplete discovery. Identify the intended workbook by
location and Excel process, and check `saved` for unsaved edits. If discovery
reports an active owner, a different build, or release still in progress, use
the owning connection or wait for release and rediscover.

Attach only when the task authorizes working on the open workbook. Use the
`workbookId` from the same controller's discovery result, as
`file attach` with `open_workbook_id` in MCP or
`excelcli session attach --workbook-id <ID>` in the CLI. Use the newly returned
session ID for subsequent commands (`data.sessionId` in CLI JSON). Attachment
keeps the workbook's unsaved edits and visibility.

Operation receipts belong to the controller that handled the original
request. A fresh MCP connection or the CLI cannot recover a receipt from a
different controller. If the original receipt is unavailable, inspect the
book's current state and any pending work before retrying a write, save,
or macro. Follow the recovery checks below while the operation is uncertain.

### Identify a running host

Use MCP `file_read` action `list` or `excelcli -q session list`. A running controller
reports `controllerBuild.host`, `version` and `sourceCommit` (null when unavailable).
A claim about the active connection needs that controller's own reply. The binary
on disk, projected client help and another chat can differ. The same build can
serve multiple controllers. Compare `controllerId` across calls. A stopped daemon
has no running build, and a closed channel has no list result. When a CLI probe
connects but the response times out, the request outcome is unknown even if the
controller has since stopped. Check the original controller before taking further
action. A malformed inventory or a count that disagrees with the sessions is
reported as `InvalidResponse`.

### Optional operation history

History is off by default. To retain limited local evidence, set
`EXCELMCP_OPERATION_HISTORY=1` in the environment of the original and recovery
hosts before they start. Do not restart a host with active work to enable it.
This applies only to [explicitly tracked batch entries](#tracked-commands-after-a-lost-reply).
The store under `%LOCALAPPDATA%/ExcelMcp/operation-history` contains a digest of
the controller, session and operation identifiers, a dispatch UUID, command,
state, UTC times and ambiguity flag. It excludes workbook paths, arguments,
procedure names and results. A private directory is required. The store holds
up to 256 records within 128 KiB. Records older than 24 hours from admission
are ignored and pruned on a subsequent successful write. The live receipt
can report `historyRecorded:false` when the latest diagnostic write failed.
This does not change the workbook command's outcome.

Include the **original** hyphenated controller UUID when looking up an operation.
Use `original_controller_id` on `file_read` action `operation-result`,
`--original-controller-id` on `excelcli session operation-result`, or
`originalControllerId` in batch args. Keep the original session and operation
IDs as well. A matching live controller returns its normal short-lived receipt.
A different running controller returns `state:"unknown"` even if it has another
receipt for the same operation ID. Inspect `historicalEvidence.status` separately.
Always use a fresh operation UUID, even after the live receipt expires.
A failed history write may leave an older observation. Only `found` provides
an observation, which cannot establish uniqueness. `pending` may be stale. Missing, disabled,
invalid, ambiguous or unavailable history cannot establish an outcome.
A stopped CLI daemon cannot perform this lookup. Never use historical evidence
to claim an existing session, confirm persisted data or repeat a command.

### Isolate a suspected idle disconnect

From the repository root on Windows with Python 3.11 or later, pass a verified
MCP executable as `$mcpExe` to the protocol smoke test. For an 80-minute idle check, run

```powershell
$env:EXCELMCP_STDIO_DIAGNOSTICS = '1'
python -B scripts/tests/fork_protocol_smoke.py --exe $mcpExe --idle-seconds 4800
```

The test uses disposable hosts. It checks a real `file_read list` after idle
on the same connection, then initializes another host and checks its list.
`controllerContinuity` is `unavailable` on older builds without IDs. Check the
case phase, exception type and optional `cleanup.stdioStopReason` on failure.
A successful test cannot establish whether a specific chat retained its pipe
during a context change. The test does not discover or open desktop workbooks.

## When a CLI subprocess returns no JSON

If a command that should return JSON produces empty or truncated stdout,
its result is unknown even if the subprocess exits with code zero. For Node
`spawn`, drain stdout and stderr separately and parse stdout after the
[`close` event](https://nodejs.org/api/child_process.html#event-close).
For `spawnSync`, check the process error, status, and captured streams.
For a batch, keep the complete NDJSON results and check the outcome of any
entry without a complete result before retrying it.

Try `excelcli -q session list` through the same launch path first. If a
PowerShell wrapper still loses the response, try the configured
`excelcli.exe` directly. Pass the same `EXCELMCP_CLI_PIPE` override if the
wrapper uses one, so you inspect the intended daemon. For a lost `session
open` response, look for the workbook in that daemon's session list and
discovery before opening it again. For a write or save, verify the live or
saved workbook state before retrying.

## After cancellation, timeout or a lost connection

Cancellation and timeout stop waiting; Excel's work may continue. Check the Excel window and discover/list sessions before retrying. Do not assume the operation failed, undo partial changes automatically, or close a workbook as cleanup. If the host exits, unsaved workbooks may remain open and visible and attached workbooks stay untouched, following upstream 2.6.0 ownership rules. Pending work can remain in a retained worker; inspect its reported state using the matching build before retrying. Changing binaries does not finish, reverse or authorize cleanup of that work. AutoSave may already have saved changes independently.

After a VBA timeout, look up the receipt if `vba.invoke` was sent with a batch
`operationId`. Check `operationPending` in `file_read list`. Once Excel is ready
again, read back the expected workbook effects before deciding whether to rerun.
Forced cleanup fails a native test run. Use the macro result and workbook
read-back to verify successful execution.

If recovery requires a process-level action, establish the exact owned process identity and current workbook state first. A process name alone does not establish ownership. Unrelated Excel instances must remain untouched.

When a visibility snapshot fails, `partialState.diagnostics.execution` separates
its exception type and HRESULT from the operation's failure. `callbackReturned`
means the callback returned normally; it does not prove saving or verify workbook
contents. `complete:false` means the available chain cannot establish one
unambiguous boundary. Original error fields and observed VBA state remain in
the response. A retained `ExcelDisconnected` session stops later batch commands
even if a partial state reports that an individual callback completed.

Disconnect errors also include `partialState.diagnostics.nativeProcess` when
the execution owner retained a native observation. Check `state` (`Alive`,
`Exited` or `Indeterminate`), `exitCode` and `nativeError` separately. An unknown
exit code is null, not zero. When available, `exitCodeHex` shows the same code
in hexadecimal and `exitedAtUtc` gives the observed exit time.
`startedAtUtcFileTime` is an exact decimal string;
keep those digits intact when comparing process identities.

`session.list` includes `recentExcelExits`, capped at 16 exact PID/creation-time
identities. This is diagnostic history held by that controller; it does not
survive a controller restart, recreate sessions or grant ownership of recovery
processes. Exit code zero confirms normal native exit, not saved workbook edits
or the cause of an earlier automation error. An unconfirmed exit never releases
ownership merely because a COM call or Quit returned.

When a macro calls `Application.Quit`, its last workbook window can disappear
while the registered Excel process remains alive. In that case discovery can
return no workbooks, `complete: false`, and the process ID in `errors`. It
does not claim the worker or manufacture a selection for attachment.

Keep the original controller connected. In a session marked `WorkerUnavailable`
with `statusSnapshot: "lastKnown"`, counts and Excel state may predate the
failure. Check the original operation, the saved file and the matching process
identity. A blocked or unconfirmed close is never permission to discard work.
For a verified disposable session with no pending work, an explicit close on
that controller can still succeed because the worker checks the current state.
Confirm the session was released and check the matching native exit before
opening a new copy. Never resend the macro to test the connection.

When a close disconnect reports `Alive`, Excel was still running when the error
was handled. If the session then disappears, compare both `processId` and
`startedAtUtcFileTime` with `recentExcelExits` from the same controller. Use
discovery to check for an open workbook and verify the saved file before retrying.

If a known worker dies before acknowledging release, the controller can retain
its newer persisted exit observation after validating both process identities,
controller generation and build. This recovers diagnostic evidence for an
already-known Excel identity; it does not adopt an unseen process or confirm an
unacknowledged workbook operation.

If the session disappears after Excel exits with a nonzero or unavailable exit
code, commands to that session report its last outcome as unknown while the
controller retains its result. An explicit successful close reply can still
confirm the close, including when the reply is retained inside a status
recording error. Check the saved file before repeating any edits.

The controller retains up to 512 recent settled session outcomes in addition to
the close diagnostic history. It keeps a close result while the worker can still
report the session. Once the old result is unavailable, retrying close returns
`SessionNotFound` without running Excel or confirming a save. Use discovery
and verify the saved file if the original result is unavailable.

`file_read list` and `excelcli session list` also return `recentCloseAttempts`.
Each entry covers an explicitly requested close on a known session and pairs
its ID with the Excel PID and exact creation time when available. The history
keeps up to 16 session/process pairs in the current controller.

When you request `close(save=true)`, the CLI and MCP require an explicit
`saved: true` in a successful response. If confirmation is missing, check
the session list, close history and saved file before retrying.

Excel MCP may repeat a readiness check before calling Save. Once it requests
the write, a lost COM reply does not trigger a second Save. Even a `Busy`
error can carry `partialState.outcome` set to `unknown`. In `partialState.save`,
a null `hasUnsavedChanges` means Excel's final state could not be confirmed.
A null `excelReportedSaveSucceeded` means no AfterSave result was observed.
When Excel MCP observes a change of location during Save, it sets
`partialState.save.pathChanged` to true. If verification fails, the flag can be
absent even after a change of path. Inspect both locations. A successful Excel
event cannot establish which copy holds the changes.

When Excel rewrites a workbook, it can [create a temporary file in the
destination folder](https://support.microsoft.com/en-us/excel/description-of-the-way-that-excel-saves-files).
Two Excel instances can report the same temporary name for different books.
Excel MCP coordinates its own writes by physical folder within one Windows
session. If another worker still holds the folder after five seconds, the
waiting write returns `Busy` before dispatch. Earlier steps can already have
succeeded, especially when transferring sheets or closing with a save.
If a sheet move or its recovery save confirms the target and then stops
at the source, both files may contain the sheet. In that case
`partialState.targetSaveConfirmed` is true and any `partialState.save`
details refer to the source. The batch stops. An absent flag gives no proof about earlier
attempts. Check both files and the retained session before continuing.
Do not start another move. If you used Save As in Excel between attempts,
run `session discover` (MCP `file_read` action `discover`) and confirm both
session paths before resuming the transfer.
This coordination does not cover cloud URLs, other computers, manual writes,
AutoSave or separate writes from VBA.

Keep the original session open. When ready, use `workbook_read get-info`
to check its path and compare the expected edits with the file on disk.
An unconfirmed Save As can leave its destination reserved, so another request
for that path can return `Conflict`. Resolve the original session before
trying the destination again. Never discard changes just to release a path.

`session.test` (MCP `file_read` action `test`) separates `canOpen` from
`excelProcessExited`. If Excel kept another workbook open, `excelProcessExited`
is false. For a confirmed exit, `nativeExit` includes the observed process
identity and exit details when available.

When Excel exits during validation, a confirmed close or a cross-file sheet transfer, a
nonzero exit code produces `ExcelExitAbnormal` in `warnings`. A confirmed exit
with no readable code produces `ExcelExitUnverified`. Check the warning's
`nativeProcess` when present. For writes, also check the saved file.
Do not repeat a save or transfer just because Excel exited abnormally.

- `closeConfirmed` records a successful close response from the session's worker.
- `sessionReleased` records that the controller removed the session and its path claims.
- `saveConfirmed` records an explicit successful save-with-close response.
- `initialSaveConfirmed` means Excel completed the first save requested by
  `close(save=true)`. A later failure can still leave newer edits unsaved and
  the workbook open. A close error returned by the worker includes the same field
  when the first save completed. A lost worker reply can leave this unknown.
- `nativeExit` adds a matching confirmed process exit when available.
- `lastFailure` preserves the latest close error's category, type and HRESULT.
  A later success can add confirmation without erasing that failure.

- `recordingFailures` reports errors publishing the worker or controller result separately.
- `priorStatusDiagnostic` preserves a worker status failure reported before dispatch, even if the close request succeeds.
- `priorSaveBlocker` records the first confirmed dialog observed during the preceding save of that session. It reports the dialog kind (`officeModal` or `vbeModal`) and time, without dialog text. The same observation is available as `operation.firstBlocker` while the save status is retained. A VBE dialog observation does not identify the underlying VBA error.

If a session has `closeReadiness: "unconfirmed"`, a worker status refresh
failed. The row can retain `canClose: false` while the owning worker is still
able to recheck an explicitly requested close. `closeReadiness: "blocked"`
indicates pending work, worker release, or a blocker from the last session status. When available, `statusDiagnostic`
reports the stage, exception type, COM HRESULT and last matching native
process observation. Keep the existing close safeguards and confirm the
original session ID before sending a targeted close.

A false confirmation field means that evidence is unavailable. An observed exit
can appear after a failed close, including a normal exit with code zero. Check the
file on disk before retrying a save. This history is not a recovery handle and
expires when the controller restarts.
### Tracked commands after a lost reply

To retain phase evidence for `range.patch-cells`, `vba.invoke`, `session.save` or `table.append`,
send the command as a single batch entry with an `operationId`. Look up the
receipt by the original session ID and UUID on the same controller. The
`operationEvidence` object reports the last confirmed boundary. A failed
command can also return it in `partialState.diagnostics.operationEvidence`.

Use `excelcli -q session operation-result --session <ID> --operation-id <UUID>`
or MCP `file_read` action `operation-result` with `workbook_session_id` and `operation_id`.
In a successful MCP batch lookup, `command` identifies the lookup itself.
Use `trackedCommand` for the original operation when the controller knows it.
Cancelling a receipt or process diagnostic lookup leaves Excel's visibility unchanged.

- `controllerAccepted` means a receipt exists. The controller may still be
  validating or queuing the request.
- `controllerDispatchStarted` means the controller entered the worker request
  path. It does not confirm delivery or admission.
- `workerAdmitted` means the worker admitted that exact command.
- `serviceResponseRecorded` means the worker recorded a Service response.
  A timeout can reach this stage while native work is pending.

For `vba.compile`, `vba.invoke` or `session.save`, `operation.firstBlocker` in the
session list can show the first confirmed Office or VBE modal observed during
the command. For tracked invocations and saves, a failure can also retain it
as `operationEvidence.firstBlocker`. This
reports the kind and time, without dialog text. A recorded observation may
outlive the prompt. Check the current `excelState` before acting. If the
session is blocked, resolve its dialog in Excel and read the session list
again before requesting close.

`initialFailure` keeps the first recorded command failure's category, type and
HRESULT when available. The separately bounded `result` retains the initial
reply if the late response is lost.
`workerFailure` contains the recorded failure category, exception type and
HRESULT when available. `nativeExit` can appear later, matched by exact PID and
creation time. An exit can follow later operations or normal cleanup. Its code
alone gives no evidence about which command caused it or what was saved.
An absent `nativeExit` means the controller has no matching observation yet.
Read `session list` or `file_read list`, then check the receipt again after the
controller observes the exit. Use `recentCloseAttempts` for a subsequent close
error. A close request after the controller has released a lost session can
report the process exit while both `saveConfirmed` and `closeConfirmed` stay false.

For a tracked `vba.invoke`, `requestedProcedure` is the unqualified selector
provided by the caller, when it can be represented as a bounded VBA identifier
or dotted identifier. It identifies the request. It does not show which VBA
statement or nested procedure was running when COM disconnected.

The selector is kept in the controller receipt, outside the worker checkpoint.
The worker checkpoint carries no workbook paths, VBA source, inputs or result
payloads. Each worker keeps its latest checkpoint, so an earlier phase may be
unavailable if the checkpoint was replaced before the controller observed it.
The controller receipt remains bounded and process-local. Use separate VBA
phase marks for individual operations inside a macro when debugging a fixture.

### Match a Windows crash report

For an owned session, `excelcli session open` and `session list`, or MCP
`file open` and `file_read list`, return an `excelProcess` observation.
When its status is `confirmed`, keep `processId` and
`startedAtUtcFileTime` together with the session ID. Compare the FILETIME
as exact decimal text. The observation records a previously checked identity
and does not authorize ending the process. A missing or unverified connection
reports `unknown`.

After `enable-macros`, `security.excelProcessContinuity` describes the
actual reopen. `notReopened` means the workbook was already opened
with approval. The approval applies to the selected workbook reopen.
`session notices` in CLI or `file_read notices` in MCP reports the
observed application `automationSecurity` for later programmatic opens
when available. This setting can change and does not establish whether
another workbook's opening event ran.

Use `excelcli session process-diagnostics --session <ID>` or
`file_read` with `action: "process-diagnostics"` and
`workbook_session_id` to take an optional snapshot. For an active owned
Excel process it reports handles, GDI and USER objects, and private bytes
where Windows permits the read. Compare the exact process identity before
and after the action. Sample a stable control and individual actions
separately. A single sample or an increase while Excel processes messages
does not establish a leak.

Add `--include-windows` in CLI or `include_windows: true` in MCP for a read-only
snapshot of an owned process's top-level windows on the caller's desktop.
Use [native window inspection](../reference/window.md#inspect-native-windows)
to compare visibility and bounds before and after a worksheet action.

After close, call the same action to look up a retained exit. A closed
workbook can share a still-running Excel process. When the process exit
isn't confirmed for that session the result is `unknown`.
`--include-crash-event` in CLI or `include_crash_event: true` in MCP
also checks the local Application log for a confirmed abnormal exit.
Retry the diagnostic read later if Windows has not written the event.
Matching preserves the original exit code and helps distinguish signatures;
it cannot tell what caused the crash or whether workbook changes persisted.

For a confirmed Excel process exit, inspect the local Windows **Application**
log around the incident for source **Application Error**, event **1000**. Match
`AppName` (`EXCEL.EXE`), `ProcessId`, and `ProcessCreationTime` in the event XML
to the receipt's process identity. The event's PID and creation time may be in
hexadecimal. Compare them numerically with the decimal `processId` and
`startedAtUtcFileTime`. PID alone can match a recycled process.

If there is an exact match, record the event time, `ExceptionCode`, and
`IntegratorReportId` when present. A missing or delayed event leaves the report
unconfirmed. Keep the event details local and omit raw messages and paths from
shared diagnostics. See [Microsoft's Application Error guidance](https://learn.microsoft.com/en-us/troubleshoot/windows-server/performance/troubleshoot-application-service-crashing-behavior).

## Keep operation and cleanup failures

When a disposable test owns the session, record its ID and confirmed
`excelProcess` when opening it. A `finally` block that throws on close can
hide the original operation failure. Preserve both replies locally and
check both the native CLI exit code and its JSON envelope.

```powershell
# $opened is the successful open reply from the configured $excelcli launcher.
$session = $opened.data.sessionId
function Invoke-RecordedCli([string[]]$Arguments) {
    $PSNativeCommandUseErrorActionPreference = $false
    $raw = & $excelcli -q @Arguments
    $exitCode = $LASTEXITCODE
    $reply = $null
    $parseError = $null
    try { $reply = $raw | ConvertFrom-Json -ErrorAction Stop }
    catch { $parseError = $_ }
    [pscustomobject]@{ ExitCode = $exitCode; Reply = $reply; ParseError = $parseError }
}
$invoke = $null
$invokeError = $null
$close = $null
$closeError = $null
try {
    $invoke = Invoke-RecordedCli @('vba', 'invoke', '--session', $session, '--procedure-name', 'Probe.Run')
    if ($invoke.ExitCode -ne 0 -or !$invoke.Reply.success) { throw 'VBA invoke failed' }
} catch {
    $invokeError = $_
} finally {
    try {
        $close = Invoke-RecordedCli @('session', 'close', '--session', $session, '--save', 'false')
        if ($close.ExitCode -ne 0 -or !$close.Reply.success) { throw 'Fixture close failed' }
    } catch {
        $closeError = $_
    }
}
$receipt = [pscustomobject]@{
    SessionId = $session
    ExcelProcess = $opened.data.excelProcess
    OperationError = $invokeError
    OperationReply = $invoke
    CleanupError = $closeError
    CleanupReply = $close
}
```

Use this pattern only where the test may discard its disposable workbook.
Treat either failure as a failed test. If the operation may have run,
inspect the retained operation receipt and workbook state before any retry.
Keep the receipt local because CLI replies can include workbook details.

## Rebuild or report a problem

The separately labeled [historical 2.4.1 patch](LEGACY.md) preserves the earlier
development line. It is archival source and must not be applied to current releases.

Use the tagged source archive or Git checkout matching the release manifest. Follow [the build and verification boundary](OVERVIEW.md#build-and-verify) and `scripts/Build-ForkRelease.ps1`. Preserve newly generated checksums and manifest; a rebuild can differ from the published binary and needs its own verification.

For a fork issue, include the version, package checksum, Windows/Excel versions, entry point and minimal reproduction. Describe observed state and which checks ran. Remove workbook contents, credentials, user-specific paths and private logs before publishing.
