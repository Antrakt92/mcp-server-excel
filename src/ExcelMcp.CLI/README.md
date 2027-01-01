# ExcelMcp.CLI - Command-Line Interface for Excel Automation

[![GitHub Release](https://img.shields.io/github/v/release/sbroenne/mcp-server-excel)](https://github.com/sbroenne/mcp-server-excel/releases/latest)
[![GitHub Downloads](https://img.shields.io/github/downloads/sbroenne/mcp-server-excel/total?label=Downloads)](https://github.com/sbroenne/mcp-server-excel/releases)
[![NuGet](https://img.shields.io/nuget/v/Sbroenne.ExcelMcp.CLI.svg)](https://www.nuget.org/packages/Sbroenne.ExcelMcp.CLI)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

**Excel automation for coding agents through terminal commands.**

Agents discover available operations through built-in CLI help. The CLI offers
the same features as the MCP Server and usually uses fewer AI tokens.

For the **Antrakt fork** on Windows x64, download the `ExcelMcp-Antrakt-CLI-…-win-x64.zip`
asset from the [fork release](https://github.com/Antrakt92/mcp-server-excel/releases/latest).
Compare `Get-FileHash -LiteralPath 'PATH-TO-ZIP' -Algorithm SHA256` with the
matching entry in that release's `SHA256SUMS` before extracting the entire
archive into its own folder. Run `.\excelcli.exe --version` from that folder.
The npm, NuGet, plugin and architecture-specific installation options below
use the upstream distribution. Keep the same launcher throughout a session.

> **Primary distribution: npm or standalone executable** — Run `npx -y @sbroenne/excelcli@latest --help` or download `excelcli.exe` from the [latest release](https://github.com/sbroenne/mcp-server-excel/releases/latest). No .NET runtime required.
> **Secondary distribution: NuGet .NET tool** — `dotnet tool install --global Sbroenne.ExcelMcp.CLI` (requires .NET 10 runtime).

The CLI provides 33 feature command categories with 456 operations matching the MCP Server, plus `session`, `service`, `batch`, and `list-actions` commands — the same capabilities without loading 33 tool schemas into context.

| Interface | Best For | Why |
|-----------|----------|-----|
| **CLI** (`excelcli`) | Agents that can run terminal commands | Built-in help without loading MCP tool definitions, usually with fewer AI tokens |
| **MCP Server** | Any MCP-compatible client | Tool discovery, persistent connection |

Coding agents can use either one; the choice is technical. Excel still requires
an interactive Windows desktop.

➡️ **[Learn more and see examples](https://excelmcpserver.dev/)**

---

## 🚀 Quick Start

### Primary Installation: npm

```powershell
npx -y @sbroenne/excelcli@latest --help
# Or install the command on your PATH:
npm install --global @sbroenne/excelcli@latest
excelcli --version
```

Requires Node.js 18+. Keep optional dependencies enabled so npm installs the
matching Windows runtime. ARM64 Node.js selects the native ARM64 package;
x64 Node.js selects the x64 package, which runs through emulation on ARM64
Windows. A missing matching runtime fails with reinstall guidance rather than
falling back to another architecture. CLI arguments follow the package name
when using `npx`, for example `npx -y @sbroenne/excelcli@latest -q session list`.
`@latest` uses normal npm caching and does not replace a running CLI service.
Before updating, inspect `session list` through the current launcher. Resolve
pending work with its owner. Save or close only as authorized and confirm
that stopping the service will not interrupt another session.

### Primary Installation: Standalone Executable

1. Download **`ExcelMcp-CLI-{version}-windows.zip`** for x64 Windows or **`ExcelMcp-CLI-{version}-windows-arm64.zip`** for ARM64 Windows from the [latest release](https://github.com/sbroenne/mcp-server-excel/releases/latest)
2. Extract `excelcli.exe` to a permanent location (e.g., `C:\Tools\ExcelMcp\`) and add the directory to your PATH
3. Verify: `excelcli --version` and `excelcli --help`

### Secondary Installation: .NET Global Tool

```powershell
# Requires .NET 10 Runtime or SDK
dotnet tool install --global Sbroenne.ExcelMcp.CLI
```

📖 **[Full Installation Guide](https://github.com/sbroenne/mcp-server-excel/blob/main/docs/INSTALLATION-CLI.md)** - PATH setup, GitHub Copilot plugin, updating, uninstalling, and troubleshooting

📚 **CLI usage guide:** See the session workflow, troubleshooting, batch example, and CI/CD guidance below.

For a closed workbook, use `excelcli session open <file>`. Add `--show` for
interactive sign-in. For a workbook already open in Excel, run
`excelcli session discover` and check `data.complete` and `data.errors`. Attach to
the intended workbook with `excelcli session attach --workbook-id <ID>`.
Pass the returned `data.sessionId` as `--session <id>`. Save or close only
when authorized. `sheet copy-to-file` and `sheet move-to-file` take
`--source-file` and `--target-file` without a session.

For a known sequence, use `excelcli batch` to avoid launching the CLI for every
step. Start with `excelcli batch --help` for runnable PowerShell examples and
input/result rules. Action help, such as `excelcli range set-values --help`,
also shows the exact batch command and argument names; no skill is required.
Use individual commands when you need to inspect a result before choosing the
next step. See [CLI batch jobs](../../docs/reference/workflows.md#cli-batch-jobs)
for the complete workflow.

VBA `protect-project`, `unlock-project`, and `verify-password` accept passwords
only in batch JSON read from stdin: use `excelcli batch --input -` or omit
`--input`. Migrate existing direct `vba protect-project --password ...` calls
and password-bearing batch files to stdin; these forms are now rejected before
connecting to the service. A file batch containing any such action is rejected
in full before its first command runs. Keep `password` inside the entry's `args`
object and `sessionId` at the entry's top level. Password text is passed exactly,
including spaces, quotes, and backslashes; encode it with a JSON serializer.

---

## 📋 What You Can Do

ExcelMcp.CLI provides **456 operations** across 33 feature command categories including Power Query, Python in Excel, Data Model/DAX, What-If Analysis, PivotTables, Excel Tables, Charts, Drawings, VBA, Ranges, Worksheets, Workbooks, QueryTables, XML Maps, Connections, and Window Management.

Drives the **actual Excel application** via COM — not a file-format parser — so live operations (Power Query refresh, recalculation, DAX evaluation, VBA execution) run for real and existing workbooks stay intact.

📚 **[Feature Overview →](https://github.com/sbroenne/mcp-server-excel/blob/main/FEATURES.md)** - Capabilities grouped by goal. Use `excelcli --help` for commands, `excelcli list-actions <command>` for compact action lists, and `excelcli <command> <action> --help` for only that action's inputs.

---

## ⚙️ System Requirements

- **Windows OS** (Windows 10/11 or Server 2016+) + **Microsoft Excel 2016 or later** — COM interop is Windows-specific and requires Excel to be installed
- **Node.js 18+** only if using npm; Windows x64 and ARM64 are supported, with the runtime selected by Node.js architecture
- **.NET 10 Runtime** only if using the NuGet .NET tool install path (not required for npm or the standalone exe)

📖 **[Full System Requirements & Optional Components](https://github.com/sbroenne/mcp-server-excel/blob/main/docs/INSTALLATION-CLI.md)** - including DAX/MSOLAP prerequisites

---

## 📖 Complete Documentation

- **[npm Package](https://www.npmjs.com/package/@sbroenne/excelcli)** - Self-contained CLI through npm (primary)
- **[GitHub Releases](https://github.com/sbroenne/mcp-server-excel/releases/latest)** - Download latest standalone exe (primary)
- **[NuGet Package](https://www.nuget.org/packages/Sbroenne.ExcelMcp.CLI)** - .NET Global Tool (secondary)
- **[GitHub Repository](https://github.com/sbroenne/mcp-server-excel)** - Source code and issues
- **[Release Notes](https://github.com/sbroenne/mcp-server-excel/releases)** - Latest updates

---

## 🚧 Troubleshooting

### Command Not Found After Installation

```powershell
# Check excelcli.exe location
Get-Command excelcli -All

# If not found, ensure the directory containing excelcli.exe is in your PATH
# The default location after extraction might be: C:\Tools\ExcelMcp\
```

### Excel Not Found

```powershell
# Error: "Microsoft Excel is not installed"
# Solution: Install Microsoft Excel (any version 2016+)
```

### VBA Access Denied

```powershell
# Error: "Programmatic access to Visual Basic Project is not trusted"
# Solution: In Excel, enable File → Options → Trust Center → Trust Center Settings
#           → Macro Settings → "Trust access to the VBA project object model"
```

### Permission Issues

Use the same Windows account and desktop as Excel. Keep the terminal at
normal privileges. Check access to the workbook and its parent folder,
including write access if you intend to save. For an existing session, use
`excelcli -q workbook get-info --session <id>` to check `data.readOnly` and
`data.fullName`. If access is blocked, resolve it with the file owner before
retrying. Do not elevate the terminal or change Office security settings.

### IRM / AIP Protected Workbooks

```powershell
# Validate an ordinary workbook through a temporary read-only Excel open
excelcli -q session test "D:\Docs\Workbook.xlsx" --timeout-seconds 120

# Inspect deterministic protection requirements before an interactive open
excelcli -q session test "D:\Docs\Protected.xlsx"

# Keep Excel visible so authentication or policy prompts can surface
excelcli session open "D:\Docs\Protected.xlsx" --show --timeout-seconds 120
```

`session test` reports `canOpen`, `isIrmProtected`, `willOpenReadOnly`, and
`requiresVisibleSession` using the same result model as MCP `file_read` action `test`. Protected
files report `canOpen:false` until interactive Excel authentication occurs. Use
`--show` whenever hidden automation would block on a sign-in, consent, or
information-protection prompt. Ordinary files are opened read-only in a temporary
Excel session and closed without saving. Check `excelProcessExited` separately
from `canOpen`. When that process exits, `nativeExit` includes available
identity and exit details. Check `warnings` for a nonzero or unavailable code.

Protection detection does not force read-only access. After visible authentication,
Excel decides the signed-in user's editing rights. `willOpenReadOnly:false` is not
a guarantee of edit access; inspect `readOnly` with `excelcli workbook get-info`
(MCP: `workbook_read` action `get-info`) before editing. Failed saves return an
error and leave the session open with any unsaved changes available for inspection.

### Daemon Status and Session Discovery

Check the exit code and `success` first. After a connection failure, run
`excelcli -q service status`. If the daemon is `running`, use
`excelcli -q session list` to check which sessions it still owns.
Both commands observe the existing service. `session discover` can start a
new daemon. Compare `data.controllerId` across list and discovery results
before relying on an earlier session ID.

| `daemonState` | How to interpret it |
| --- | --- |
| `stopped` | No service is currently visible. If no request was accepted, status can succeed with `running:false` and list can return an empty array. A stopped service has no controller ID. |
| `starting` | Startup is in progress. Wait for readiness before checking again. |
| `running` | The service responded. Only a successful list confirms its inventory. |
| `unresponsive` | The daemon or its control pipe is present but communication failed. A timeout reports `running:true` and a nonzero exit code without `data.sessions`. |

If the endpoint disappears after accepting a call, the outcome can remain
`unknown` even when the daemon now shows as `stopped`. Check `partialState`
and the error before continuing. Never infer an empty inventory from a failure.

Status and list allow up to 10 seconds for communication. This includes a
busy control pipe served by an embedded controller without a CLI startup
marker. When no daemon, startup or control pipe is detected, both commands
use a brief connection check and recheck availability after a failed connection.
Daemon startup allows up to 30 seconds.

An expired command or shutdown wait does not authorize terminating the service
or Excel. The affected workbook remains open and may still change. If the service
exits for another reason while its Excel instances remain alive, automatic startup
keeps their process identities separately and starts a new service without closing
or attaching to them. `service status` and `service stop` include
`retainedExcelProcessCount` and `retainedExcelProcesses`, with each copy's
`processId`, UTC `startTime`, and `workbookState: "unknown"`. Stopping an
already-stopped service leaves these Excel copies open.
`service stop` requests a graceful shutdown. A timeout or cancellation can
leave the service running. Check the exit code, `success` and any
`data.shutdownWarning`, then confirm `service status` before switching binaries.
A retained workbook can still contain unsaved changes.
Use `session discover`, check `data.complete` and `data.errors`, then attach
with `session attach --workbook-id <ID>` to inspect the intended workbook.
Do not infer that an unknown workbook is empty or safe to terminate.

Excel work runs in separate private workers. Status and the tray read recorded
information, so a responsive service does not prove that Excel is ready.
Commands for workbooks in the same Excel application share one execution owner.
If a stopped service retained a worker, explicit discovery can reconnect to it
after the old service process exits; pending edits are not repeated. A different
product build or another running owner is reported rather than replaced.

**Close All Sessions** in the CLI tray includes attached workbooks. Review
the list before choosing **Yes** to save, **No** to discard changes, or
**Cancel** to leave the entire selection open. A failed close or an unconfirmed
save stops the sequence. Earlier closes still count. Inspect the remaining
sessions individually before retrying. **Exit** offers to save only workbooks
opened by ExcelMCP and leaves attached workbooks open. Choosing **No** on
**Exit** keeps unsaved workbooks open and makes them visible.

The menu keeps its order while open. If two files have the same name, check
the parent folder or session ID. After Save As, a reopen, or a switch from
Protected View to editing, a previous selection can expire. Reopen the menu
and check the new location before deciding again. If a location is missing
or stale, run `excelcli session list` and `excelcli session discover`. Use
`excelcli session attach` for a workbook that needs reconnecting. Review
all workbooks in a recovery session before closing it explicitly from the CLI.

A close can stop after its initial save. If the response includes
`initialSaveConfirmed: true`, check the file already written and the live
workbook before deciding how to handle any further edits.

A successful command and a clean Excel exit are separate outcomes.
`ExcelExitAbnormal` means Excel exited with a nonzero code.
`ExcelExitUnverified` means Excel exited but its exit code was unavailable.
Inspect the saved workbook before continuing. Do not replay a confirmed write.
On tray exit, shutdown warnings are saved beside the private service tracking
record under `%TEMP%\ExcelMcp\cli-daemon` as `<pipe-hash>.json.shutdown.txt`.
The process does not wait for you to dismiss a notification.

---

## 🛠️ Advanced Usage

### Scripting & Automation

This PowerShell 7.4 script refreshes two existing queries in one writable
session opened exclusively for the job. Supply its ID and the expected absolute
path. Use the same CLI that opened the session. Set `$cli` to its full path
if you extracted the ZIP. Confirm the queries and their sources are approved
first. Keep other writers out of this session. Excel AutoSave can persist
changes immediately.

```powershell
param(
    [Parameter(Mandatory)][string]$SessionId,
    [Parameter(Mandatory)][string]$ExpectedPath
)

$ErrorActionPreference = 'Stop'
$cli = 'excelcli'
$listing = & $cli -q session list | ConvertFrom-Json
if ($LASTEXITCODE -ne 0 -or $listing.success -ne $true) { throw 'Session listing failed.' }
$owned = @($listing.data.sessions | Where-Object sessionId -CEQ $SessionId)
if ($owned.Count -ne 1 -or $owned[0].filePath -ne $ExpectedPath -or
    $owned[0].isAttached -ne $false -or $owned[0].auditOnly -ne $false -or
    $owned[0].operationPending -ne $false -or $owned[0].activeOperations -ne 0) {
    throw 'Expected one idle, owned session outside audit mode.'
}

$info = & $cli -q workbook get-info --session $SessionId | ConvertFrom-Json
if ($LASTEXITCODE -ne 0 -or $info.success -ne $true -or
    $info.data.fullName -ne $ExpectedPath -or $info.data.readOnly -ne $false) {
    throw 'Could not confirm the intended writable workbook.'
}

$commands = @(
    @{ command = 'powerquery.refresh'; args = @{ queryName = 'Sales Data' } }
    @{ command = 'powerquery.refresh'; args = @{ queryName = 'Costs' } }
)
$lines = @(ConvertTo-Json -InputObject $commands -Depth 4 -Compress |
    & $cli -q batch --session $SessionId --input - --stop-on-error)
$exitCode = $LASTEXITCODE
$results = @($lines | ForEach-Object { ConvertFrom-Json -InputObject $_ -NoEnumerate })
if ($exitCode -ne 0 -or $results.Count -ne $commands.Count) {
    throw 'Refresh incomplete. Inspect the results and session before continuing.'
}
for ($i = 0; $i -lt $commands.Count; $i++) {
    if ($results[$i].index -ne $i -or $results[$i].command -cne $commands[$i].command -or
        $results[$i].success -ne $true) {
        throw "Unexpected or failed refresh at index $i. Inspect the session."
    }
}
$results
```

This script leaves the workbook open. Inspect the actual data before an
authorized save or close. A failed command can leave partial
changes or work still running. Inspect that same session before retrying.
Keep replies local because they can include workbook data.

Each command prints a JSON result and exits with code 0 on success. It exits
with code 1 when the command fails or its result reports `success: false` (for
example, a `powerquery refresh-all` where one query failed), so scripts can
check `$LASTEXITCODE`. In `batch` output, such a line has `success: false`, and
`--stop-on-error` stops there. In the portable fork through 5.24.0, a rejected
save can otherwise be followed by a close. Check the result before closing
in a separate call.

In current source, unconfirmed Excel operations, failed save commands
(including `session.close` with `save:true`) and failures with `partialState.save`
or `partialState.targetSaveConfirmed: true` stop the batch even without this option. A failed CLI `service.status` or
`service.ping` check allows the next command by default.

Individual commands and batch items return `command`, `success`, `durationMs`,
and optional `data`, `warnings`, `error`, and `partialState`. Batch items add
only `index`; the old `commandSummary` and `result` fields are removed.
Read business fields under `data` and failure details under `error.message`
and `error.category`. This also applies without quiet mode or redirection.
Help and version output remain human-readable.

Results retain warnings, errors, partial state, and inspection boundaries.
Power Query lists omit formula previews; use `powerquery view` for full M code.
Use bounded reads and paging options when less data is needed.
See [result details and migration examples](../../docs/reference/workflows.md#reading-results).

### Incremental batch input

`excelcli -q batch --stream` keeps one client running for dependent commands.
Send one complete JSON object per line on stdin; each result is flushed before
the client waits for the next command. The caller can inspect `data` and choose
the next command while keeping stdin open. Closing stdin ends the client; it
does not save or close workbook sessions.

Streaming uses the same `group.action`, camelCase `args`, session selection,
result schema, and `--stop-on-error` policy as ordinary batch. It accepts stdin
only (`--input -` is also allowed), ignores blank lines, and does not accept JSON
arrays or multiline objects. A failed initial connection produces an indexed error for
that line, and the next valid line retries unless execution stops. A line
with an invalid command object (for example, `targetPath` outside `args`)
fails before the CLI can identify a save. Without `--stop-on-error`, the next
line can still close the workbook and discard edits. If an Excel operation has
an unknown outcome, the stream stops. Check it before retrying a write. The final
exit code is nonzero if any entry failed.

### CI/CD Integration

Run workbook automation on a dedicated, self-hosted Windows runner with
desktop Excel in an interactive session. GitHub-hosted runners lack Excel.
Use a verified CLI installation and an explicitly provisioned test workbook.
Run jobs sequentially and keep private replies out of CI logs. Stop on any
failed or missing result. Do not save or discard changes as automatic cleanup.

## ✅ Tested Scenarios

The CLI ships with real Excel-backed integration tests that exercise the session lifecycle plus worksheet creation/listing flows through the same commands you run locally. Execute them with:

```powershell
dotnet test tests\ExcelMcp.CLI.Tests\ExcelMcp.CLI.Tests.csproj --filter "Layer=CLI"
```

These tests open actual workbooks, issue `session open/list/close`, and call `excelcli sheet` actions to ensure the command pipeline stays healthy.

---

## 🤝 Related Tools

- **[MCP Server](https://github.com/sbroenne/mcp-server-excel/blob/main/src/ExcelMcp.McpServer/README.md)** - For conversational AI (Claude Desktop, VS Code Chat) — distributed as `mcp-excel.exe`
- **[VS Code Extension](https://marketplace.visualstudio.com/items?itemName=sbroenne.excel-mcp)** - One-click Excel automation in VS Code
- **Issues & Discussions**: [GitHub](https://github.com/sbroenne/mcp-server-excel)
- **Full docs**: [excelmcpserver.dev](https://excelmcpserver.dev/)

---

## 📄 License

MIT License - see [LICENSE](https://github.com/sbroenne/mcp-server-excel/blob/main/LICENSE) for details.

---

**Built with ❤️ for Excel developers and automation engineers**
