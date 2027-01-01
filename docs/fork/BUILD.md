# Build portable fork packages

The upstream release, MCP Registry, and plugin workflows run only in the upstream repository.
Use the portable build below for this fork's GitHub Releases.

From a clean checkout, use Windows, PowerShell 7.4 or later, and the SDK pinned in `global.json`.
For a new release, select an unused fork version from the full change range first:

```powershell
$forkVersion = '<reviewed-unused-version>'
pwsh -NoProfile -File scripts/Build-ForkRelease.ps1 -Version $forkVersion -OutputDirectory "artifacts/fork/$forkVersion"
```

The command builds both self-contained Windows x64 executables and packages each with the original license, fork notice and a standalone README. It writes `SHA256SUMS` and `RELEASE-MANIFEST.json`. It never publishes a release, invokes hosted CI, launches the packaged applications or runs desktop Excel tests. Normal .NET dependency restore may access the configured package feeds; `-NoRestore` is available when the required runtime-specific assets are already restored.

The inherited local CLI build hook stops background CLI services belonging to
this source checkout before rebuilding. It validates their executable paths and
process identities; it does not save workbooks or terminate Excel. Inspect and
finish your own active CLI work before building. Use a separate source checkout
for release preparation. Do not suppress that hook by pretending to be hosted CI.

Use `-DotNetExecutable` to select the pinned SDK executable explicitly. The builder checks its reported version. Existing final output directories are refused; choose a new directory rather than overwriting a release.

`-AllowDirtySource` is for development experiments only. Its manifest records `sourceDirty: true`; `sourceCommit` and `sourceTree` identify HEAD, not the uncommitted filesystem. Public release packages should come from the committed, clean source revision being tagged.

Build in a checkout with no other writers. The builder rechecks HEAD, its tree
and Git status before installing packages and refuses observed source changes.
Development builds with dirty source do not identify or reproduce uncommitted
file contents through their HEAD metadata.

The builder checks native PE architecture and version metadata. These are packaging checks, not protocol, lifecycle, workbook or numerical acceptance. Run the relevant tests and actual process checks separately and retain sanitized release verification evidence. Rebuild after any source change; the manifest must describe the packages actually uploaded.

For archive verification and switching versions, see [recovery](RECOVERY.md).

The canonical upstream npm/registry/extension metadata is at 2.6.13. The
portable fork builder explicitly applies the supplied fork version to all compiled assemblies and
release package metadata; it does not publish those other channels.

Native ADO interop generation also requires Microsoft's TlbImp 4.8.9037.0 from
the .NET Framework 4.8.1 SDK. Use the official Microsoft developer pack or a
reviewed isolated extraction of its signed tools. The local
`AdoTypeLibraryImporterPath` MSBuild property can select that executable without
changing global SDK resolution; validate it with
`scripts/Import-AdoDefinitions.ps1 -ImporterPath <TLBIMP_EXE> -ValidateOnly`.
Do not bypass compiler checks or change Office/security policy to build.
When using an isolated importer, set the process environment variable
`AdoTypeLibraryImporterPath` to that same reviewed executable before running
`Invoke-ExcelFreeTests.ps1`. The ADO definition tests forward it as a default
parameter to direct script calls; explicit importer arguments still take
precedence, and Microsoft signature/version checks remain mandatory. Without
this variable, direct script tests use the standard Developer Pack location.

Fork 5.0.0 includes upstream 2.6.12. Build the clean merged source with `-Version 5.0.0` and follow the [verification procedure](VERIFICATION-5.0.0.md). See the [fork changelog](CHANGELOG.md) for the MCP path, batch, trace, and CLI pipe changes.

Fork 4.1.0 retains upstream 2.6.11 and exposes 445 operations. Build clean,
committed release source with `-Version 4.1.0`, then follow
[4.1.0 verification](VERIFICATION-4.1.0.md) against the extracted packages.
Dependencies and existing command inputs are unchanged from 4.0.0.

Fork 4.0.0 retains upstream 2.6.11 and exposes 445 operations. Build clean,
committed release source with `-Version 4.0.0`, then follow
[4.0.0 verification](VERIFICATION-4.0.0.md) against the extracted packages.
The release requires migration of CLI password calls to batch JSON on stdin.
Building packages does not switch an installed or running version.

Fork 3.6.0 retains upstream 2.6.11 and exposes 443 operations. Build clean,
committed release source with `-Version 3.6.0`, then follow
[3.6.0 verification](VERIFICATION-3.6.0.md) against the extracted packages.
Building packages does not switch an installed or running version.

Fork 3.5.1 retains its original [verification route](VERIFICATION-3.5.1.md).

Fork 3.3.0 retains its original [verification route](VERIFICATION-3.3.0.md).

Fork 3.2.0 packages retain their upstream 2.6.6 base and original
[verification route](VERIFICATION-3.2.0.md).

To reproduce an existing release, start from its exact tagged source and use its
version. A version tag pointing at different source is refused before the build.
Fork 3.1.0 integrates upstream 2.6.4 and exposes 436 operations. Build it from its
release source with `-Version 3.1.0`, then follow
[3.1.0 verification](VERIFICATION-3.1.0.md) against the extracted packages.
Building packages does not switch an installed or running version.

Fork 3.0.1 includes upstream 2.6.1 and the subsequent chart-label maintenance fix
(`efd33740`). Its [verification route](VERIFICATION-3.0.1.md) remains historical.
Existing fork 3.0.0 release
archives and their verification receipts retain their original upstream 2.6.0
base; source synchronization does not rebuild or replace published assets.

## Required acceptance before publication

Build in a separate clean checkout at the intended tag commit. Use a Windows
x64 desktop with Excel, Python 3.11 or later with pywin32 and GitHub CLI access to this
fork's last stable release. The test user must already allow the fixture's VBA
project access and macro execution. Leave Office security settings unchanged.
Run tests serially and leave user workbooks alone. Use a new private evidence
directory outside the release assets and the checkout.

Fetch the previous stable tag and its full history. Prepare a private checklist
from the six original builder outputs. This step checks the tag against GitHub
and stops before starting Excel.

```powershell
$packages = "artifacts/fork/$forkVersion"
$review = Join-Path ([IO.Path]::GetTempPath()) "excel-review-$([guid]::NewGuid().ToString('N')).json"
python -B scripts/tests/fork_release_gate.py --packages $packages --prepare-review $review
if ($LASTEXITCODE) { throw "Could not prepare release notes." }
```

Inspect the diff from `previousCommit` to `sourceCommit`. Review each commit
(including merges), changeset fragment and listed dependency file touched in
the range, even if a later commit removed or reverted the change. Check exact
versions and distinguish shipped dependencies from build tools. For each item
fill **one** field in the UTF-8 JSON and leave the other empty.

- Use `note` for one public line without the bullet marker, e.g.
  `Excel now reports when a workbook cancels a save.`
- Use `omit` for a private reason, e.g.
  `Adds tests for the save cancellation already covered above.`

Repeat identical wording to group related commits. The first occurrence sets
the order. Keep keys, descriptions and version fields intact. Check the wording
against the code and tests yourself. The gate checks coverage and cannot judge
the accuracy of a summary. Keep the checklist private.

```powershell
$evidence = Join-Path ([IO.Path]::GetTempPath()) "excel-acceptance-$([guid]::NewGuid().ToString('N'))"
python -B scripts/tests/fork_release_gate.py --packages $packages --review $review --evidence $evidence
if ($LASTEXITCODE) { throw "Release acceptance failed. Inspect $evidence before continuing." }
```

The check launches a synthetic navigation fixture on a separate Windows desktop.
If Excel is not registered under HKLM App Paths, pass `--excel` with the full
path to the installed EXCEL.EXE. Keep the navigation evidence directory private.
The test checks the owned windows, observed navigation and a modeless form frame.
It does not operate a user desktop or establish coverage of arbitrary modal forms.

The packaged MCP must also identify a saved VBA form, procedure and button binding,
and recalculate a synthetic two-stage allocation across sheets. The gate checks
both sets of inputs, formula dependencies, the totals after reopening and clean
process exits. The receipt includes `isolatedNavigation`, `applicationMap`
and `calculationRoundtrip` in `releaseGate`.

The check requires the six original builder outputs. It verifies ZIP contents,
the bundled executable, the MCPB launch command and Registry metadata. It tests
protocol startup, idle health, controller identity, broken stdout and parent loss.
The CLI and MCP each create, change, save and reopen disposable workbooks. Tests
cover VBA, a UserForm button, a worksheet button, macro shortcuts and desktop process
exit. A separate client checks controller isolation. After discarding an operation
reply, the test reconciles the receipt and verifies duplicate rejection on a synthetic
counter. Never replay a user write on the strength of a transport error.

The benchmark downloads the previous stable MCP ZIP and checks its GitHub digest.
It measures both builds on the same machine, with three fresh hosts per build.
Each run writes and reads 100,000 values, writes 100,000 formulas, saves and reopens
the file, and verifies all results. It alternates 20 individual calls with a batch
of 20 and compares them with one rectangular read. A median slowdown must exceed
both 50% and 100 ms (20 ms for the rectangle) to fail. The final sample after
205 operations must stay within 256 additional handles and 128 MiB of additional
private memory per process after warmup. These are local regression thresholds.
A failure needs investigation and a fresh run on clean outputs.

After success, include the generated `release-notes.md` from the evidence directory
in the GitHub release body. Keep installation and verification instructions alongside
it. Carry its bullets into the [fork changelog](CHANGELOG.md) with the actual UTC
publication date. The receipt records the public Markdown SHA-256 and review
counts. Never upload the checklist or the evidence directory.

Success adds `VERIFICATION-RESULTS.json` and refreshes `SHA256SUMS`. Keep raw logs
and process identities private. Upload only the seven verified files from the
output directory. The [publication workflow](OVERVIEW.md#build-and-verify) checks
the receipt against the tagged tree and the public bundle before publishing to
the Registry. The local gate itself has no publishing step.

## Building code that references Core

If your own .NET project references `Sbroenne.ExcelMcp.Core` directly, rebuild
it with the matching sources. `ISheetCommands.CopyToFile` returns
`SheetCopyToFileResult` and `IChartConfigCommands.SetAxisScale` has a new
optional `resetToAuto` parameter. Update implementations of those interfaces
too. The generator no longer emits unused `ServiceRegistry` request records.
For example, callers constructing those records can use the typed command
methods directly. The CLI and MCP still accept the same command names.

## Toolchain compatibility

Use the .NET 11 SDK selected by `global.json` (11.0.101). For tests and
framework-dependent builds, install the .NET 10 SDK alongside it to provide
the .NET 10, Desktop and ASP.NET Core runtimes. Check `dotnet --version` and
`dotnet --list-runtimes` from the repository root. The portable CLI and MCP
packages remain self-contained .NET 10 applications.

SDK 11.0.101 ships Roslyn 5.12. The build temporarily uses
`Microsoft.Net.Compilers.Toolset` 5.13 to load the repository analyzers and
generators. Only the compiler runs with major-version roll-forward in its
own process so a shared .NET 10 compiler cannot load the wrong version of
`System.Collections.Immutable`. When the pinned SDK supplies Roslyn 5.13 or
later, remove the toolset reference and the compiler overrides together.
Verify a clean build, the analyzer and generator tests, and package output
on a machine with both runtimes installed.

StreamJsonRpc 2.26.154 still uses the MessagePack 3 formatter API. Keep
MessagePack and MessagePack.Annotations together on 3.1.13 until a compatible
StreamJsonRpc is available. The daemon uses JSON, so a successful handshake
alone misses this incompatibility. Run the Service test
`StreamJsonRpc_LoadsWithResolvedMessagePackDependencies` when updating either
package, then verify the CLI and MCP packages.

The introduction and the World Bank briefing both pin HyperFrames 0.10.85.
Project checks and short preview renders passed for the tracked assets.
The World Bank video uses the tracked substitute clips unless the original
footage has been prepared locally.

Issue Triage is compiled from its Markdown source with gh-aw 1.4.8. See the
[setup instructions](../../.github/workflows/docs/issue-triage-setup.md) for
the exact compiler ref and validation commands.
