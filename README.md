<h1 align="center">Excel MCP Server for Windows</h1>

<p align="center">Use your AI assistant or PowerShell to work in desktop Excel.<br>Inspect formulas, refresh Power Query, edit VBA and check what changed after saving.</p>

<p align="center">
  <a href="https://excelmcp-antrakt.vercel.app/quickstart/"><strong>Quick Start</strong></a>
  · <a href="https://excelmcp-antrakt.vercel.app/tools/"><strong>Search tools</strong></a>
  · <a href="https://github.com/Antrakt92/mcp-server-excel/releases/latest"><strong>Download</strong></a>
  · <a href="https://excelmcp-antrakt.vercel.app/demo/"><strong>Watch the 35-second demo</strong></a>
  · <a href="https://excelmcp-antrakt.vercel.app/"><strong>Website</strong></a>
</p>

<p align="center">
  <a href="https://github.com/Antrakt92/mcp-server-excel/releases/latest"><img src="https://img.shields.io/github/v/release/Antrakt92/mcp-server-excel?color=14745a" alt="Latest release"></a>
  <a href="https://registry.modelcontextprotocol.io/v0.1/servers/io.github.Antrakt92%2Fmcp-server-excel/versions/latest"><img src="https://img.shields.io/badge/MCP_Registry-view_listing-1c5555" alt="View the official MCP Registry entry"></a>
  <a href="LICENSE"><img src="https://img.shields.io/github/license/Antrakt92/mcp-server-excel" alt="MIT license"></a>
</p>

<a href="#try-a-read-only-audit"><img width="1120" src="docs/fork/sample-audit.svg" alt="Try the sample audit. West leads with $150 of $350 in fictional revenue across 10 units."></a>

**Did a row disappear, or did the numbers change?** [Compare two example files](https://excelmcp-antrakt.vercel.app/quickstart/#compare-files) without opening Excel. The comparison finds one hidden row and no edits to values or formulas. [Find an MCP action](https://excelmcp-antrakt.vercel.app/tools/) for tasks like exporting a PDF, tracing formulas or refreshing Power Query.

**Requires Windows x64, Microsoft Excel 2016 or later and an interactive desktop.** The portable packages include the .NET runtime. Install Excel separately.

**Antrakt Fork** builds on [Stefan Broenner’s ExcelMcp](https://github.com/sbroenne/mcp-server-excel) and uses the native Excel COM interface. For this fork, use the downloads below. The package links in the [upstream README](README.upstream.md) install the original distribution.

**Step-by-step guides** · [Claude Desktop](https://excelmcp-antrakt.vercel.app/claude-desktop/?via=github) · [ChatGPT](https://excelmcp-antrakt.vercel.app/chatgpt/?via=github) · [VS Code](https://excelmcp-antrakt.vercel.app/vs-code/?via=github) · [Excel VBA](https://excelmcp-antrakt.vercel.app/vba/?via=github) · [Power Query](https://excelmcp-antrakt.vercel.app/power-query/?via=github)

## Choose a package

Choose **one** file under **Assets** in the [latest Windows release](https://github.com/Antrakt92/mcp-server-excel/releases/latest). If you found this server on [Glama](https://glama.ai/mcp/servers/Antrakt92/mcp-server-excel) or in the [MCP Registry](https://registry.modelcontextprotocol.io/v0.1/servers/io.github.Antrakt92%2Fmcp-server-excel/versions/latest), use these same local packages. The server runs on your PC alongside Excel.

| Your setup | Download | Get started |
| --- | --- | --- |
| VS Code, Codex or a local stdio client | **MCP** ZIP | [Connect the server](#connect-an-mcp-client) |
| Claude Desktop or another MCPB client | **MCPB** extension | [Install the bundle](#connect-an-mcp-client) |
| PowerShell or a script | **CLI** ZIP | [Run the CLI](#use-the-cli) |

These packages are unsigned. Compare `Get-FileHash -LiteralPath 'PATH-TO-DOWNLOADED-ASSET'` with the matching filename in [SHA256SUMS](https://github.com/Antrakt92/mcp-server-excel/releases/latest/download/SHA256SUMS) from the same release before installing.

[Release manifest](https://github.com/Antrakt92/mcp-server-excel/releases/latest/download/RELEASE-MANIFEST.json) · [Verification results](https://github.com/Antrakt92/mcp-server-excel/releases/latest/download/VERIFICATION-RESULTS.json) · [Changelog](docs/fork/CHANGELOG.md)

## What this fork adds

| When you want to… | Try this |
| --- | --- |
| Inspect a closed workbook without saving it | Open a [read-only session](#try-a-read-only-audit). Page through large ranges with agent edits and macros blocked. |
| Check a report before exporting a PDF | [Inspect saved print areas](docs/reference/workbook.md#check-a-report-before-printing) for visible errors, hidden rows and missing formula results. |
| Change a VBA module | [Pass its source hash](docs/fork/AGENT-WORKFLOWS.md) before writing, then check the source Excel stored. |
| Find out what a save changed | [Try two sample files](https://excelmcp-antrakt.vercel.app/quickstart/#compare-files) to spot a hidden row. For a VBA change, [see the demo results](docs/fork/landing/demo-receipt.json). |
| Work out whether to retry a write | [Check the controller and original operation](docs/fork/RECOVERY.md#when-an-mcp-connection-closes). A lost reply leaves the result uncertain. |

[Browse Excel features](FEATURES.md) · [Agent workflows](docs/fork/AGENT-WORKFLOWS.md) · [Upgrade help](#upgrading)

## Connect an MCP client

For MCPB, verify the download, then use the desktop client's extension installer. In Claude Desktop, select the local bundle in the extension settings if your device policy allows unsigned extensions. If you already configured Excel MCP manually, keep one connection so the tool list stays unambiguous.

For a manual stdio connection, extract the MCP ZIP and configure your client to launch `Sbroenne.ExcelMcp.McpServer.exe`. Replace the executable path with your extraction location in this example for clients that use `mcpServers`.

```json
{
  "mcpServers": {
    "excel-antrakt": {
      "command": "C:/Tools/ExcelMCP/MCP/Sbroenne.ExcelMcp.McpServer.exe",
      "env": { "EXCELMCP_TELEMETRY_MODE": "off" }
    }
  }
}
```

Restart or reconnect that client connection after changing its executable. Updating files does not replace a server already running in memory. For VS Code, follow the [Quick Start setup steps](https://excelmcp-antrakt.vercel.app/quickstart/#connection).

If a client reports `Transport closed`, see [how to reconnect and recover an
open workbook](docs/fork/RECOVERY.md#when-an-mcp-connection-closes).

## Use the CLI

Extract the CLI ZIP. Check the command list and the local service from PowerShell.

```powershell
.\excelcli.exe --help
.\excelcli.exe session list
```

MCP and CLI provide the same underlying Excel capabilities through different interfaces. Each has its own controller and session IDs. Use the connected tool descriptions or CLI help for the exact command and parameter spelling.

## Try a read-only audit

1. Download the [sample sales workbook](https://excelmcp-antrakt.vercel.app/quickstart/ExcelMcp-Sample-Sales.xlsx) and leave it closed. It contains three rows of fictional sales.
2. Replace the path below with the path to your copy. Paste the prompt into your connected assistant.

> Use Excel MCP to open `C:\Work\ExcelMcp-Sample-Sales.xlsx` in a read-only session. List the worksheets, read `Sales!B6:D9`, and report total units, total revenue and the region with the highest revenue. Close the session without saving.

**Check the answer** against the sample. You should get **10 units**, **$350 total** and **West** in first place with **$150**.

<details>
<summary>PowerShell example · list the worksheets and verify the file hash</summary>

Run this in the extracted CLI folder. Set the path to the downloaded sample and leave it closed.

```powershell
$path = (Resolve-Path 'C:\Work\ExcelMcp-Sample-Sales.xlsx' -ErrorAction Stop).Path
$before = (Get-FileHash -LiteralPath $path).Hash
$opened = .\excelcli.exe -q session open $path --read-only | ConvertFrom-Json
if (-not $opened.success) { throw $opened.error.message }

$session = $opened.data.sessionId
$listed = $false
try {
    if (-not $opened.data.auditOnly) { throw 'Expected an audit session.' }
    .\excelcli.exe -q sheet list --session $session
    if ($LASTEXITCODE -ne 0) { throw 'Sheet listing failed.' }
    $listed = $true
}
finally {
    .\excelcli.exe -q session close --session $session
    $closeExit = $LASTEXITCODE
    if ($closeExit -ne 0 -and -not $listed) {
        Write-Warning "Closing failed. Check session $session before retrying."
    }
}
if ($closeExit -ne 0) { throw 'Closing the audit session failed.' }
if ((Get-FileHash -LiteralPath $path).Hash -ne $before) {
    throw 'The saved workbook changed.'
}
'Workbook SHA-256 unchanged.'
```

The output includes the sheet list and close result.

</details>

In an MCP client, use `file` action `open` with `read_only: true`. Pass the returned session ID as `workbook_session_id` to `worksheet_read` action `list`, then use `file` action `close` with the same ID and `save: false`. See [persistent inspection](docs/fork/AGENT-WORKFLOWS.md#persistent-inspection) for the session limits. To try an edit, use the [sample workbook script](examples/README.md).

## Upgrading

Use the [latest fork release](https://github.com/Antrakt92/mcp-server-excel/releases/latest) and check the [fork changelog](docs/fork/CHANGELOG.md) for what changed. Finish active workbook sessions before switching packages, then reconnect your MCP client or restart the CLI service. See [upgrade and recovery](docs/fork/RECOVERY.md).

<details>
<summary>Older installations · changes to CLI output, flags and password input</summary>

## Migrate password calls from fork 3.6.0

Replace direct `vba protect-project --password ...` calls and password-bearing
batch files with serialized batch JSON on stdin. This applies to `protect-project`,
`unlock-project` and `verify-password`. A file batch containing any password action
runs no commands; ordinary file batches remain supported. MCP tool inputs remain
available.

In PowerShell 7, with `$sessionId` already set to the target session:

```powershell
$password = Read-Host 'Known VBA project password' -MaskInput
@{
    command = 'vba.unlock-project'
    sessionId = $sessionId
    args = @{ password = $password }
} | ConvertTo-Json -Depth 4 -Compress | .\excelcli.exe batch --input -
Remove-Variable password
```

Use command `vba.protect-project` with the new value in `args.password` when
configuring protection. Omitting `--input` also reads stdin. Password text is
preserved exactly, including nonempty all-space values; missing, null and empty
passwords are invalid. Keep credentials out of arguments, files and logs.

Unlocking an already accessible project does not verify the supplied password.
Verification requires a real locked-project challenge; accepted input also opens
current-session access. Neither action removes protection settings, saves or
reopens the workbook. Inspect unknown/error state before retrying: cancellation
is not rollback. See [agent workflows](docs/fork/AGENT-WORKFLOWS.md#vba-project-passwords).

## Migrate from fork 2.5.4

Fork 3.0.0 was based on upstream 2.6.0 and introduced the CLI changes below. Fork 3.0.1 includes upstream 2.6.1 maintenance and the later chart-label fix; no migration is needed from 3.0.0. Published 3.0.0 archives and verification receipts keep their original 2.6.0 source base.

CLI commands and batch entries now use a common JSON envelope. Read workbook results under `data`, failure details under `error`, and operation time under `durationMs`; check top-level `success` and the process exit code. Batch entries retain `index`. Update scripts that used the old result wrapper or command summary.

Replace CLI `--sheet` with `--sheet-name` and `--range` with `--range-address`. The old aliases are rejected. Optional result-field selection has also been removed; use current action help to update saved requests. MCP clients should rediscover the tool surface after reconnecting; replies continue to provide JSON text and structured content.

Normal file opens disable VBA macros. Running a macro does not enable them: the separate `file enable-macros` operation requires explicit approval and permission to reopen a saved owned workbook (CLI: `session enable-macros --approved --allow-reopen`). Audit sessions reject macro execution, workbook edits, calculation and saving. See [agent workflows](docs/fork/AGENT-WORKFLOWS.md) and [upgrade/recovery](docs/fork/RECOVERY.md) before continuing an existing automation.

</details>

## Workbook safety

**Already have the workbook open?** Discover it and attach to the intended workbook when supported. For edits, confirm the target and use a writable session. Ordinary opens disable VBA macros. Authorize macro execution separately and only for code you trust.

**Privacy** · Excel runs under your Windows account. Tool results can include data and paths sent to your chosen assistant. The portable fork packages default to telemetry off. See [privacy](PRIVACY.md) and [operating boundaries](SECURITY.md#system-and-trust-boundaries).

Normal shutdown closes saved workbooks opened by the host, leaves unsaved workbooks open and visible without saving or discarding them, and leaves attached workbooks untouched. Cancellation stops the caller's wait; it does not authorize saving, closing, discarding or rolling back workbook changes. Inspect the current session and Excel window before retrying. Excel AutoSave may independently persist edits.

Do not terminate unrelated Excel or MCP processes during recovery. See [recovery](docs/fork/RECOVERY.md).

## Command coverage

The combined catalogue provides **64 MCP tools across 33 feature areas, with 453 operations**. Browse [all 453 operations](FEATURES.md) or inspect the connected server's tool descriptions. Counts are checked against the compiled contracts.

## Source and contributions

- **Bug, setup problem or feature request?** Pick a template in [this fork's issue tracker](https://github.com/Antrakt92/mcp-server-excel/issues/new/choose). Include the release version and a synthetic example. Keep workbook data, credentials, private paths and unsanitized logs out of public reports.
- **Contributing a change?** See the [contributor guide](CONTRIBUTING.md) to prepare a pull request against this fork's `main`.
- **Suspected vulnerability?** [Report it privately](https://github.com/Antrakt92/mcp-server-excel/security/advisories/new) and read the [security policy](SECURITY.md) for what to include.

See the [fork overview](docs/fork/OVERVIEW.md) for build and verification details.

## Credits and license

ExcelMcp was created by **Stefan Broenner** and its upstream contributors. This fork retains the original [MIT license](LICENSE) and copyright notice. Fork maintenance is by **Antrakt92**. This is an independent project and does not claim endorsement by the upstream author, Microsoft or OpenAI. See [FORK-NOTICE.md](FORK-NOTICE.md).
