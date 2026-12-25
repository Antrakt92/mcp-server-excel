# Security Policy

[**Report a vulnerability privately**](https://github.com/Antrakt92/mcp-server-excel/security/advisories/new) · [Ordinary bugs](https://github.com/Antrakt92/mcp-server-excel/issues/new/choose) · [Privacy](PRIVACY.md)

This policy covers the [Antrakt Excel MCP fork](https://github.com/Antrakt92/mcp-server-excel) for Windows.
[Stefan Broenner and contributors](https://github.com/sbroenne/mcp-server-excel)
maintain the original distribution separately.

## Supported releases and reporting

| Distribution | Support |
| --- | --- |
| [Latest stable fork release](https://github.com/Antrakt92/mcp-server-excel/releases/latest) | Current line for fixes to the MCP server, bundle and CLI |
| Previous fork releases | Retained for rollback and reproducibility |
| Upstream packages | Contact the upstream project through its own reporting channel |

Sign in to GitHub and use the [private reporting form](https://github.com/Antrakt92/mcp-server-excel/security/advisories/new).
Use that discussion for follow-up and disclosure coordination. If the form is
unavailable, ask for a private channel without disclosing details publicly.
There is no promised response or remediation deadline.

**Include** the affected fork version, package, client, starting workbook state,
expected boundary, observed impact and a minimal example with synthetic data.
**Exclude** credentials, connection strings, customer workbooks, personal data and
unredacted logs. Keep details and attachments out of public issues and pull requests.

## Before opening your first workbook

1. Verify the [unsigned download](https://github.com/Antrakt92/mcp-server-excel/blob/main/docs/fork/RECOVERY.md) against the checksum for the exact release and filename.
2. Start with a [synthetic sample in read-only mode](https://excelmcp-antrakt.vercel.app/quickstart/#first-audit). Check which client receives the tool results.
3. For edits, confirm the target and use a writable session. Keep macros disabled unless you trust the code and intend to run it. After a lost reply, [inspect the operation](https://github.com/Antrakt92/mcp-server-excel/blob/main/docs/fork/RECOVERY.md#when-an-mcp-connection-closes) before retrying.

## System and trust boundaries

ExcelMCP controls installed desktop Microsoft Excel through native COM in the
current Windows user's session. MCP stdio and the CLI are equal entry points;
controllers delegate Excel work to local worker processes. Excel, Office add-ins,
Windows permissions, the chosen MCP client and the AI assistant are part of the
operating environment.

The product runs with the current user's permissions. It is not a filesystem
sandbox or a boundary against other software already running as that user. Absolute-path
normalization and physical workbook identity tracking do not restrict access to an
approved directory. Creating new workbooks is restricted to `.xlsx`
and `.xlsm`; opening existing workbooks delegates format support to Excel.

Treat workbook contents, formulas, VBA and Power Query code, external connections
and tool arguments as untrusted inputs. Authorize operations for the selected
workbook. Returned tool results can include requested workbook data, source code
and paths; the MCP client and assistant determine how they handle those results.
Telemetry is a separate data flow described in [PRIVACY.md](PRIVACY.md).

## Controls and limitations

- Windows named-pipe ACLs restrict controller access to the current user's SID.
  Private workers also validate their recorded owner process and creation time.
  The CLI daemon intentionally accepts commands from other processes running as
  that same user. A pipe name alone is not an authorization control.
- Product IPC uses stdio and Windows named pipes. This does not make Excel or
  workbook operations network-isolated: network paths, remote workbooks, data
  connections, Office services and add-ins may involve external systems using
  the user's access. Do not assume that UNC paths or network drives are blocked.
- Normal workbook opens disable VBA macros and external-link updates. Enabling
  macros requires the separate approved saved-workbook reopen workflow; opening
  event code can then execute. VBA project access is a separate Office setting.
  Excel and organization policies still govern protected content and editing.
- Persistent audit sessions (`read_only:true` in MCP, `--read-only` in the CLI)
  reject agent mutations, explicit calculation, macro execution, security changes
  and saving before dispatch. This API restriction does not prevent interactive
  editing, every Excel opening/background action, or all network activity.
- Requested visibility, authentication and recovery can show Excel windows.
  `Visible=false` and `DisplayAlerts=false` are not permanent security guarantees.
- Cancellation and timeout do not undo workbook edits or establish that Excel has
  stopped. Session ownership, pending work and partial failures must remain
  observable. Inspect current state before retrying a mutation or closing it.
- Guarded VBA edits check the expected source fingerprint and read back stored
  code. A partial failure reports observed state; it does not automatically roll
  back or discard workbook changes. VBA execution remains an authorized code
  execution capability, not a sandbox for untrusted macros.
- Bounded range and VBA result limits constrain specific responses. They do not
  guarantee a total memory, execution-time or resource bound for every inherited
  Excel operation. Diagnostic output is not a complete durable security audit log.

See [agent workflows](https://github.com/Antrakt92/mcp-server-excel/blob/main/docs/fork/AGENT-WORKFLOWS.md),
[recovery](https://github.com/Antrakt92/mcp-server-excel/blob/main/docs/fork/RECOVERY.md) and
[workbook opening notices](docs/reference/behavioral-rules.md#opening-notices-and-blocked-content)
for the implemented workflows and their limits.

## Validation and repository safeguards

The repository contains compiler checks, dependency review, Dependabot and CodeQL workflows.
Check the results for the specific revision. The fork uses a local Windows build and acceptance checks.
Stable GitHub releases trigger a separate [MCP Registry workflow](https://github.com/Antrakt92/mcp-server-excel/blob/main/.github/workflows/publish-fork-mcp-registry.yml)
that checks the bundle URL and SHA-256. Inherited upstream publication workflows stay disabled.

Required checks and branch protection are repository settings that must be
verified separately. Passing compilation or static analysis does not establish
native Excel correctness, complete COM cleanup, workbook integrity or runtime
acceptance. Release receipts bind actual package checks to source and executable
hashes; see [the release verification route](https://github.com/Antrakt92/mcp-server-excel/blob/main/docs/fork/OVERVIEW.md#distribution).

Report reproducible defects in these boundaries with their actual caller,
workbook state and impact. Do not include private workbook data in public
reproductions.
