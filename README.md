<p align="center">
  <a href="https://excelmcp-antrakt.vercel.app/quickstart/?via=github"><strong>Setup</strong></a>
  · <a href="https://github.com/Antrakt92/mcp-server-excel/releases/latest"><strong>Download</strong></a>
  · <a href="https://excelmcp-antrakt.vercel.app/tools/?via=github"><strong>Tools</strong></a>
  · <a href="https://excelmcp-antrakt.vercel.app/?via=github"><strong>Website</strong></a>
</p>

<a href="https://excelmcp-antrakt.vercel.app/?via=github">
  <picture>
    <source media="(max-width: 600px)" srcset="docs/fork/shift-studio.svg#mobile">
    <img width="1280" src="docs/fork/shift-studio.svg" alt="Excel MCP, Antrakt Fork. An AI agent builds a shift tracker, fixes a VBA bug in the overnight calculation and checks that three shifts total 22 hours. Illustrated example.">
  </picture>
</a>

# Excel MCP Server for Windows

Give your AI agent a job in **desktop Excel**. It can inspect a workbook, edit a VBA procedure, run tests with your approval and check what Excel saved. For repeatable scripts, `excelcli` uses the same C# engine.

> Build me a shift tracker. Make sure a shift from 22:00 to 06:00 counts as eight hours. Test the calculation and add a weekly dashboard.

In the illustration, the first calculation gives **−16 hours**. The agent fixes the midnight case, checks all three shifts and verifies the **22-hour** total. [See the VBA and test cases](https://excelmcp-antrakt.vercel.app/vba/?via=github#shift-tracker).

**Want to see a real workbook change?** [Watch the 35-second recording](https://excelmcp-antrakt.vercel.app/demo/?via=github). A one-word VBA edit also changes document metadata. The [saved comparison](docs/fork/landing/demo-receipt.json) flags the extra change.

## Choose a package

You need **Windows x64, desktop Excel 2016 or later and an interactive desktop**. The packages include the .NET runtime. Install Excel separately.

Choose one file under **Assets** in the [latest Windows release](https://github.com/Antrakt92/mcp-server-excel/releases/latest).

| Your setup | Download and connect |
| --- | --- |
| [VS Code](https://excelmcp-antrakt.vercel.app/vs-code/?via=github), Codex or a local stdio client | **MCP ZIP** · [Configure the server](#connect-an-mcp-client) |
| [Claude Desktop](https://excelmcp-antrakt.vercel.app/claude-desktop/?via=github) or another MCPB client | **MCPB** · [Install the bundle](#connect-an-mcp-client) |
| PowerShell or a script | **CLI ZIP** · [Run the CLI](#use-the-cli) |

These packages are unsigned. Before installing, compare the output of `Get-FileHash -LiteralPath 'PATH-TO-DOWNLOADED-ASSET'` with the matching filename in [SHA256SUMS](https://github.com/Antrakt92/mcp-server-excel/releases/latest/download/SHA256SUMS) from the same release.

[Release manifest](https://github.com/Antrakt92/mcp-server-excel/releases/latest/download/RELEASE-MANIFEST.json) · [Verification results](https://github.com/Antrakt92/mcp-server-excel/releases/latest/download/VERIFICATION-RESULTS.json) · [Changelog](docs/fork/CHANGELOG.md) · [Upgrade help](#upgrading)

## What this fork adds

The **Antrakt Fork** builds on [Stefan Broenner’s ExcelMcp](https://github.com/sbroenne/mcp-server-excel). Both use Excel’s native COM interface. This fork adds checks for the moments when an agent reads, edits or saves a workbook.

- **“Inspect this file without changing it.”** A [read-only audit](#try-a-read-only-audit) blocks edits, macro execution and saves through the session.
- **“Did someone edit that cell?”** [Conditional edits](docs/reference/range.md#conditional-cell-edits) check the expected values before writing and verify the results. A late conflict can leave partial changes.
- **“Fix just this procedure.”** [Guard a VBA edit](docs/fork/AGENT-WORKFLOWS.md#vba-source-and-function-results) with the source hash from the last read. A mismatch stops the replacement.
- **“Why did sales drop?”** [Compare two sample files](https://excelmcp-antrakt.vercel.app/compare-excel-files/?via=github) without starting Excel. One row is hidden. Values and formulas are unchanged.
- **“Will this print correctly?”** [Inspect saved print areas](docs/reference/workbook.md#check-a-report-before-printing) for visible errors, hidden rows and missing formula results before exporting a PDF.
- **“Did that write finish?”** After a disconnect, [check the original operation](docs/fork/RECOVERY.md#when-an-mcp-connection-closes) before you retry.

[Why this fork](https://excelmcp-antrakt.vercel.app/why/?via=github) · [Agent workflows](docs/fork/AGENT-WORKFLOWS.md) · [Power Query walkthrough](https://excelmcp-antrakt.vercel.app/power-query/?via=github) · [Sharing results with ChatGPT](https://excelmcp-antrakt.vercel.app/chatgpt/?via=github)

## Optional agent skill

[Excel MCP skill](docs/fork/skills/excel-mcp/SKILL.md) · [Try the two-workbook exercise](docs/fork/skills/excel-mcp/references/audit.md) · [Build a shift tracker](docs/fork/skills/excel-mcp/references/application.md)

If your client supports `SKILL.md`, copy the complete [`excel-mcp` folder](docs/fork/skills/excel-mcp) from this repository into its skills directory. Keep `references` and `agents` beside `SKILL.md`. Otherwise open a guide and share the relevant steps with your agent. The guides are optional and separate from the server downloads.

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

Restart or reconnect that client connection after changing its executable. Updating files does not replace a server already running in memory. For VS Code, follow the [Quick Start setup steps](https://excelmcp-antrakt.vercel.app/quickstart/?via=github#connection).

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

<a href="https://excelmcp-antrakt.vercel.app/quickstart/?via=github#first-audit"><img width="1120" src="docs/fork/sample-audit.svg" alt="Sample sales workbook. West leads with $150 of $350 in fictional revenue across 10 units."></a>

1. Download the [sample sales workbook](https://excelmcp-antrakt.vercel.app/quickstart/ExcelMcp-Sample-Sales.xlsx) and leave it closed. It contains three rows of fictional sales.
2. Replace the path below with the path to your copy. Paste the prompt into your connected assistant.

> Use Excel MCP to open `C:\Work\ExcelMcp-Sample-Sales.xlsx` in a read-only session. List the worksheets, read `Sales!B6:D9`, and report total units, total revenue and the region with the highest revenue. Close the session without saving.

**Check the answer** against the sample. You should get **10 units**, **$350 total** and **West** in first place with **$150**.

<details>
<summary>PowerShell example · list the worksheets and verify the file hash</summary>

Run this in the extracted CLI folder. Set the path to the downloaded sample and leave it closed.

```powershell
& {
    $ErrorActionPreference = 'Stop'
    $PSNativeCommandUseErrorActionPreference = $false
    function Invoke-ExcelSampleCommand {
        $command = $args[0..1] -join '.'
        $raw = .\excelcli.exe -q @args
        $code = $LASTEXITCODE
        try { $reply = ($raw -join "`n") | ConvertFrom-Json -ErrorAction Stop }
        catch { throw "$command returned invalid JSON (exit $code)." }
        if ($code -ne 0 -or $reply.command -cne $command -or
            $reply.success -isnot [bool] -or !$reply.success) {
            throw "$command failed or was not confirmed (exit $code). $($reply.error.message)"
        }
        $reply.data
    }

    $path = (Resolve-Path -LiteralPath 'C:\Work\ExcelMcp-Sample-Sales.xlsx').ProviderPath
    $before = (Get-FileHash -LiteralPath $path).Hash
    $opened = Invoke-ExcelSampleCommand session open $path --read-only
    $session = $opened.sessionId
    if ([string]::IsNullOrWhiteSpace($session) -or
        $opened.auditOnly -isnot [bool] -or !$opened.auditOnly) {
        throw 'No confirmed audit session. Check session list before continuing.'
    }

    $failures = @()
    try {
        $sheets = (Invoke-ExcelSampleCommand sheet list --session $session).worksheets
        if (!$sheets) { throw 'No worksheets returned for the sample.' }
        $sheets.name
    } catch { $failures += $_.Exception.Message }
    try { $null = Invoke-ExcelSampleCommand session close --session $session }
    catch { $failures += $_.Exception.Message }
    if ($failures) { throw "Session $session. $($failures -join ' ')" }
    if ((Get-FileHash -LiteralPath $path).Hash -ne $before) {
        throw 'The saved workbook changed.'
    }
    'Workbook SHA-256 unchanged.'
}
```

The script lists the worksheet names and checks the file hash after a confirmed close. If a reply is missing, run `.\excelcli.exe session list` and [check the session](docs/fork/RECOVERY.md#when-a-cli-subprocess-returns-no-json) before retrying.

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

Normal shutdown closes saved workbooks opened by the host, leaves unsaved workbooks open and visible without saving or discarding them, and leaves attached workbooks untouched. Cancellation stops the caller’s wait. It does not authorize saving, closing, discarding or rolling back workbook changes. Inspect the current session and Excel window before retrying. Excel AutoSave may independently persist edits.

Do not terminate unrelated Excel or MCP processes during recovery. See [recovery](docs/fork/RECOVERY.md).

## Command coverage

The development branch includes `range.preview-patch` and `vba.compile`.
The 5.22.0 release has 453 operations. Check the connected tool schema before
using features from this branch.

The combined catalogue provides **64 MCP tools across 33 feature areas, with 455 operations**. Browse [all 455 operations](FEATURES.md) or inspect the connected server's tool descriptions. The build checks these counts against the compiled contracts.

Find this fork on [Glama](https://glama.ai/mcp/servers/Antrakt92/mcp-server-excel) and in the [MCP Registry](https://registry.modelcontextprotocol.io/v0.1/servers/io.github.Antrakt92%2Fmcp-server-excel/versions/latest). The [upstream README](README.upstream.md) links to the original distribution.

## Source and contributions

- **Bug, setup problem or feature request?** Pick a template in [this fork's issue tracker](https://github.com/Antrakt92/mcp-server-excel/issues/new/choose). Include the release version and a synthetic example. Keep workbook data, credentials, private paths and unsanitized logs out of public reports.
- **Contributing a change?** See the [contributor guide](CONTRIBUTING.md) to prepare a pull request against this fork's `main`.
- **Suspected vulnerability?** [Report it privately](https://github.com/Antrakt92/mcp-server-excel/security/advisories/new) and read the [security policy](SECURITY.md) for what to include.

See the [fork overview](docs/fork/OVERVIEW.md) for build and verification details.

## Credits and license

ExcelMcp was created by **Stefan Broenner** and its upstream contributors. This fork retains the original [MIT license](LICENSE) and copyright notice. Fork maintenance is by **Antrakt92**. This is an independent project and does not claim endorsement by the upstream author, Microsoft or OpenAI. See [FORK-NOTICE.md](FORK-NOTICE.md).
