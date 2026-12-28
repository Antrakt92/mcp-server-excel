# Check a portable Excel MCP installation

Run the [read-only installation check](../../scripts/check-fork-installation.ps1)
from a trusted checkout in PowerShell 7.4 or newer on Windows. Use both extracted
Windows x64 ZIPs and the three verification files from the same
[Antrakt release](https://github.com/Antrakt92/mcp-server-excel/releases).
Follow [Verify a download](RECOVERY.md#verify-a-download) before extracting.

## Stage a new version

1. Use Windows x64 with desktop Excel 2016 or later and an interactive desktop.
   The ZIPs include their .NET runtime. For a client-managed MCPB installation,
   use that client's extension controls instead of editing its files.
2. Pick the release you intend to use. For example, for `v5.22.0`, download
   `ExcelMcp-Antrakt-MCP-5.22.0-win-x64.zip` and
   `ExcelMcp-Antrakt-CLI-5.22.0-win-x64.zip` plus the three files below.
   Substitute your version throughout. Check the original downloads before use.
3. Create a fresh version directory such as `C:\Tools\ExcelMCP\5.22.0`.
   Keep the old directory and note its configured command for rollback.
   Extract the full MCP and CLI archives into separate `mcp` and `cli`
   subdirectories. Keep the notices from each ZIP. Place the three unchanged
   verification files in `evidence`. The following paths must exist.

```text
<root>/
  evidence/SHA256SUMS
  evidence/RELEASE-MANIFEST.json
  evidence/VERIFICATION-RESULTS.json
  mcp/Sbroenne.ExcelMcp.McpServer.exe
  cli/excelcli.exe
```

## Dry run before switching

From the checkout root, check the staged files while leaving the active client
on its current version. Stop here for a dry run.

```powershell
pwsh -NoProfile -File ./scripts/check-fork-installation.ps1 -Directory 'C:\Tools\ExcelMCP\5.22.0' -ExpectedVersion 5.22.0
```

The optional `-ExpectedVersion` takes the exact version without a leading `v`.
Without it, the tool checks consistency against the supplied release files
even if you accidentally staged a different version.
For a different layout, add `-EvidenceDirectory`, `-McpDirectory` or
`-CliDirectory` with the corresponding local folders. No files need to move.
The check does not launch a server, open Excel, contact GitHub, modify settings
or close processes. It emits JSON without paths, command lines or workbook data.

| Exit | Meaning | Next step |
| --- | --- | --- |
| 0 | Both executable hashes match, Excel COM is registered and the process check found no discrepancy. Zero hosts is valid. | Confirm the connection in the client you intend to use. |
| 1 | At least one executable, registration or running host needs attention. | Read the individual fields and `actions`. Preserve existing work before reconnecting. |
| 2 | Evidence is missing, unsupported, inconsistent or for another requested version. | Check the selected version and all three evidence files. No executable is certified. |

During staging, an old host may explain exit 1. Confirm `mcp` and `cli` both
say `verified`, check `excelCom` and account for every difference before switching.
If the folder contains the wrong build, a hash differs, or registration is
unconfirmed, resolve that first. Never overwrite an active executable.

## Switch one connection

Finish or hand over pending work in the old client. Resolve any uncertain saves
and preserve unsaved edits. Disconnect only the connection being upgraded.
For a client supporting `mcpServers`, merge the following entry into its local
configuration, preserving unrelated entries and settings. Update the existing
entry if present. Avoid enabling a second connection to the same server.

```json
{
  "mcpServers": {
    "excel-antrakt": {
      "command": "C:/Tools/ExcelMCP/5.22.0/mcp/Sbroenne.ExcelMcp.McpServer.exe",
      "env": { "EXCELMCP_TELEMETRY_MODE": "off" }
    }
  }
}
```

For a client with another configuration format, select local stdio, the absolute
server executable path and no arguments. See [Connect an MCP client](../../README.md#connect-an-mcp-client).
Point scripts to the matching `cli\excelcli.exe` separately.

1. Reconnect in the intended client. Confirm initialization and tool discovery.
   Call `file_read` with `{"action":"list"}` and check for success and a
   `controllerId`. An empty list is valid. A closed transport provides no list.
2. Where available, compare `controllerBuild.version` and
   `controllerBuild.sourceCommit` with the doctor's `build`. A missing field
   leaves that part of the identity unknown. Verify the client's configured
   path and startup information. A changed controller requires reconciliation
   before repeating prior work.
3. For CLI users, run the selected executable with `--version` and then
   `-q list-actions`. Check the exit status and the commands needed by your
   scripts. The CLI daemon has [its own identity](RECOVERY.md#identify-a-running-host).
   Neither CLI result proves the chat connection.
4. Repeat the installation check. Resolve mixed versions client by client.
   Test the required actions on a disposable sample before returning to work.

## Roll back or remove a portable install

For rollback, finish or hand over work first. Recheck the retained version
with its own evidence, restore the previous command and CLI paths, reconnect
and repeat the readiness checks. This cannot undo workbook edits.

For removal, identify every client, wrapper and daemon using the specific
directory. Finish or hand over their work and disconnect through the owning
clients. Remove only the corresponding registrations and path references.
After confirming no process still uses that directory and no workbook or
unrelated file lives there, move only that version directory to the Recycle
Bin. Leave a locked directory in place until its owner is known and finished.
The host summary alone cannot establish that removal is safe.

## Interpret the results

- `build` combines the fork version and source commit. The check compares the
  manifest and verification receipt with the checksum list and each other,
  including the source tree, clean build, release gate and both package identities.
  It hashes the extracted executables. It does not hash the original ZIPs or
  independently authenticate the publisher.
- `excelCom` checks the Excel application registration and its local server entry.
  A registration can outlive an installation. This check cannot prove activation,
  licensing, macro access or a successful workbook operation.
- `mcpHosts` counts matching, different and unknown product versions among
  named MCP server processes in the current Windows session. Multiple distinct
  observed versions set `mixed`. An inaccessible process can make the check
  incomplete. Version metadata cannot prove which executable serves a particular
  chat. The CLI daemon and arbitrary launchers are outside this inventory.
- After an update, use [Switch versions](RECOVERY.md#switch-versions). Check
  `file_read` action `list` in the intended client. If the connection or
  controller changed, [reconcile interrupted operations](RECOVERY.md#when-an-mcp-connection-closes)
  before repeating any write.

Run the fixture-only checks with
`pwsh -NoProfile -File ./scripts/tests/Test-ForkInstallation.ps1`. They simulate
file reads, process inventory and registration without using a running Excel instance.
