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

Both video projects pin HyperFrames 0.10.69. Project checks and short preview
renders passed for the tracked assets. The World Bank video uses the tracked
substitute clips unless the original footage has been prepared locally.

Issue Triage is compiled from its Markdown source with gh-aw 1.4.8. See the
[setup instructions](../../.github/workflows/docs/issue-triage-setup.md) for
the exact compiler ref and validation commands.
