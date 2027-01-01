# Fork overview

This Windows fork connects MCP clients and scripts to desktop Excel. Start with
the [sample audit](https://excelmcp-antrakt.vercel.app/quickstart/#first-audit),
[browse the command catalogue](../../FEATURES.md), or check the [fork changelog](CHANGELOG.md).

[Version 5.25.0](CHANGELOG.md#5250--2027-01-01) builds on upstream 2.6.13.
You can [capture a floating VBA form](../reference/screenshot.md) without bringing Excel forward.
[Compare two saved files](https://excelmcp-antrakt.vercel.app/quickstart/#compare-files)
to distinguish hidden rows from cell edits. The [comparison guide](../reference/workbook.md#compare-saved-workbook-packages)
explains incomplete scans and VBA form metadata. If you lose a reply, read the
[recovery guide](RECOVERY.md#when-an-mcp-connection-closes)
before resuming an interrupted edit.

## Earlier release lines

ExcelMCP — Antrakt Fork is maintained at [Antrakt92/mcp-server-excel](https://github.com/Antrakt92/mcp-server-excel). The 3.0.0 release line starts from upstream [v2.6.0](https://github.com/sbroenne/mcp-server-excel/tree/v2.6.0). Fork 2.5.4 was based on upstream 2.5.3. The major version reflects incompatible CLI JSON output and removed options inherited in this upgrade; see [migration](../../README.md#migrate-from-fork-254).

Fork 3.0.1 integrates upstream 2.6.1 and the subsequent chart-label maintenance fix (`efd33740`) while preserving fork lifecycle and workbook fixes. It is a patch release for fixes, dependency updates and guidance; it introduces no new public capability or migration. Published 3.0.0 packages and their verification receipts identify their original 2.6.0 source base.

Fork 4.1.0 retains upstream 2.6.11, MCP SDK 2.3.1 and the existing 445-operation
catalogue. It adds structured operation/snapshot and native-process diagnostics,
bounded controller exit history and safer batch stopping after a disconnect.
Existing 4.0.0 inputs remain supported; see [4.1.0 verification](VERIFICATION-4.1.0.md).

Fork 4.0.0 retains upstream 2.6.11 and MCP SDK 2.3.1. It adds known-password
VBA project unlocking and verification, exact whitespace-preserving password
validation, and screenshot fixes for normal, frozen and split views. The
catalogue has 445 operations through 64 MCP tools across 33 feature areas. CLI password
actions now require batch JSON on stdin; direct password flags and file batches
containing those actions are refused. See [migration](../../README.md#migrate-password-calls-from-fork-360).

Fork 3.6.0 retained upstream 2.6.11 and MCP SDK 2.3.1. It introduced native VBA project
password configuration through MCP and CLI, with explicit save/reopen and
printable ASCII passwords. Its catalogue has 443 operations through 64 MCP
tools across 33 feature areas. Existing 3.5.1 inputs remained supported.

See the [fork changelog](CHANGELOG.md) for dated release notes, dependency versions,
migration details and changes made after the latest published packages.

Fork 3.1.0 integrates upstream 2.6.4, including chart text formatting, native
PivotCache sharing and close-stage timings. It exposes 436 operations through
63 MCP tools across 33 feature areas. Earlier packages retain their original
source and verification receipts. Downloading a release does not switch an
already running MCP/CLI process.

Fork 3.2.0 integrates upstream 2.6.6 and exposes 437 operations. It adds worksheet
scroll/selection controls and recovery when caller cancellation races with a
completed open/create reply. Recovery asks Excel to show that session without
saving, closing or repeating workbook work. See the [3.2.0 notes](CHANGELOG.md#320--2026-10-31).
Earlier 3.1.0 packages and their verification receipts remain unchanged.

Fork 3.3.0 integrates upstream 2.6.7 and exposes 438 operations. It adds chart
title placement and axis line formatting, protects existing named ranges against
creation aliases, and updates extension packaging dependencies. See the
[3.3.0 notes](CHANGELOG.md#330--2026-11-01).

## Scope

Fork 3.4.1 integrates the accepted upstream numeric-error fix through `edb5eada`.
Value/formula reads and trace previews were already protected in the fork;
the new repair prevents a numeric formula from being reported as a blocked spill.
There are no new dependencies, public contracts or migration steps. See the
[3.4.1 notes](CHANGELOG.md#341--2026-11-02).

Fork 3.4.0 integrates upstream 2.6.8 and its subsequent dependency maintenance.
It restores compact `list-actions` discovery, including session commands, and
removes bundled agent skills while keeping native help and reference pages.
Existing fork workbook safeguards and CLI JSON fixes remain in place. See the
[3.4.0 notes](CHANGELOG.md#340--2026-11-02).

Fork 3.3.1 fixes structured CLI JSON arguments: camelCase fields retain VBA
argument types and range/table sort settings, while PascalCase remains supported.
The upstream base, dependencies and operation counts are unchanged. See the
[3.3.1 notes](CHANGELOG.md#331--2026-11-01).

The fork hardens the MCP process boundary: stdin EOF, terminal stdout failure, owning-client lifetime, a single JSON-RPC stdout stream, and bounded outstanding request admission through cancellation cleanup. It uses native Excel for workbook operations. Current fork additions include persistent audit sessions, bounded range reads and formatting summaries, guarded whole-module replacement and typed VBA invocation. [Agent workflows](AGENT-WORKFLOWS.md) describes their inputs and limits.

CLI connection drain is bounded after shutdown: clients receive the existing response grace, then retained transport pipes are closed after two seconds. This closes connections, not workbook operations. Generated MCP replies reuse the normalized Service result, preserving public content, error classification and telemetry. Screenshot conversion keeps its existing path.

Upstream 2.6.0 isolates Excel work in private workers and defines workbook lifetime and cancellation recovery. Normal shutdown hands unsaved workbooks back open and visible, attached workbooks remain untouched, and timeout/cancellation does not authorize closing, saving or discarding workbooks. The governing design is [ADR-005](../ADR-005-SESSION-AND-FAILURE-OWNERSHIP.md). Older forced-close or automatic-save behavior must not be transplanted from the 2.4.1 patch.

The earlier cumulative 2.4.1 lifecycle patch is historical work. If distributed as a legacy recovery asset, it is labeled separately and is not the recommended current runtime. Its stress results and timings do not establish correctness or performance for the current release.

## Measuring the website

Start each production test tab at [the site in QA mode](https://excelmcp-antrakt.vercel.app/?qa=1). Keep that parameter on test links if session storage is disabled. Local and preview hosts always skip analytics. Run `node --test docs/fork/tests/analytics.test.cjs` to check events without contacting Google.

Use the GA4 landing page report for consenting sessions. Compare the share that reached Quick Start (`setup_guide_view`) with the share that clicked a package (`package_download_click`). A direct visit to Quick Start counts as a view. For the ordered path use a same-session funnel with a page view, `setup_guide_click`, then `package_download_click`. Segment the final event by `package_type`. Keep release page clicks (`release_link_click`) separate. Before December 27, 2026 that event also included package clicks.

Campaign links can use `?via=github`, `glama`, `mcpservers`, `reddit`, `excel`, `vba` or `mcp`. Attribute only visits with consent. GitHub download counters can include our own checks and automated downloads. Neither measure establishes installations.

## Distribution

The MCP and CLI ZIPs are portable Windows x64 distributions with a bundled .NET runtime. Installed desktop Excel and an interactive Windows session are still required. Fork downloads come from this fork's GitHub releases; upstream npm, extension, marketplace and installer links remain upstream distributions unless explicitly identified otherwise.

Starting with 5.4.0, the fork publishes an MCPB desktop extension containing the same Windows x64 server as its MCP ZIP. The generated `server.json` identifies this bundle by its release URL and SHA-256 for MCP Registry publication.

Each release includes `SHA256SUMS`, `RELEASE-MANIFEST.json` and `VERIFICATION-RESULTS.json`. Preserve them with the downloaded packages. GitHub's automatic source archives provide the tagged source snapshot. Use the verification results attached to the exact release you downloaded.
For the latest stable build see [current verification results](https://github.com/Antrakt92/mcp-server-excel/releases/latest/download/VERIFICATION-RESULTS.json).
The [4.1.0 report](VERIFICATION-4.1.0.md) covers that historical release only.
Follow [recovery](RECOVERY.md) before switching versions.

### Directory listings

The [Glama listing](https://glama.ai/mcp/servers/Antrakt92/mcp-server-excel) points to the local Windows server. [glama.json](../../glama.json) identifies the GitHub maintainer. Glama's hosted releases require a separate container build. Users with desktop Excel should follow the [Windows setup guide](https://excelmcp-antrakt.vercel.app/quickstart/).

The [searchable index](https://excelmcp-antrakt.vercel.app/tools/) lists names and actions from the indicated release. When refreshing it, use a fresh server from the verified MCP ZIP, initialize it, request `tools/list` and compare every tool name and `inputSchema.properties.action.enum` with the index. Check the tool and action totals, update the version link, and test the search with JavaScript enabled and the disclosures with it disabled. Keep parameters and defaults in the connected server’s schema.

## Build and verify

Use the SDK in `global.json` and PowerShell 7.4 or later. Follow [scripts/AGENTS.md](../../scripts/AGENTS.md), [testing guidance](../../tests/AGENTS.md) and the repository build instructions. The fork packaging entry point is [scripts/Build-ForkRelease.ps1](../../scripts/Build-ForkRelease.ps1); inspect its help for current parameters.

Run the [required Windows release checks](BUILD.md#required-acceptance-before-publication) and publish the verified portable packages with the authenticated GitHub CLI. Publishing a stable fork release triggers [Publish fork to MCP Registry](https://github.com/Antrakt92/mcp-server-excel/actions/workflows/publish-fork-mcp-registry.yml). The verifier from `main` checks the latest release, tag ancestry, release gate, public manifest and bundle. It uses GitHub Actions OIDC and checks the exact version and the active latest listing in `io.github.Antrakt92/mcp-server-excel` against the bundle URL and SHA-256.

If no run starts, open the fork's [Actions tab](https://github.com/Antrakt92/mcp-server-excel/actions) as an administrator. GitHub may have disabled workflows on the fork even when repository permissions still allow Actions. Review the workflows before re-enabling them. For recovery, dispatch the fork workflow on `main` with the exact latest stable tag. It checks for an existing listing first. After an uncertain response it retries reads only. The inherited upstream Actions publication routes remain disabled on this fork.

If GitHub Actions dispatch is unavailable, download `server.json` and the matching MCPB from that stable release and verify both against `SHA256SUMS`. Run the [official MCP publisher](https://modelcontextprotocol.io/registry/quickstart) to validate the manifest, authenticate as the namespace owner and publish that exact file. Verify the [public latest entry](https://registry.modelcontextprotocol.io/v0.1/servers/io.github.Antrakt92%2Fmcp-server-excel/versions/latest) and compare the version, bundle URL and SHA-256 with GitHub before marking the step complete.

Verification must distinguish compilation and tests without Excel, actual stdio/process lifetime checks, and tests using desktop Excel. Passing protocol tests does not prove workbook behavior, native dialogs, rendering or numerical correctness. A release manifest records what was actually checked and any omitted checks; older receipts do not replace new validation.

For lifecycle changes, include EOF, broken stdout with stdin still open, and parent exit while another writer retains stdin. Warm the same workload before comparing resources. Measure a bounded workload and shutdown; do not advertise an all-day leak guarantee or performance improvement without matching evidence.

### Stdio diagnostics

The MCP server attempts one sanitized stderr line on a nonzero host exit.
For a fuller shutdown trace, set `EXCELMCP_STDIO_DIAGNOSTICS=1` in the MCP
client's environment for the next server launch. On managed process exit, the
server attempts one stderr line such as
`ExcelMCP stdio stopped: reason=stdin_eof exit=0`. The line contains the first
observed stop reason and the process exit code. It carries no workbook or
request details. An abrupt kill or closed stderr may leave no line. A separate
client connection is still needed after the transport closes.

## Maintenance boundary

Keep fork changes separate from unrelated upstream behavior. Preserve upstream license attribution, source contracts, calculation behavior and workbook ownership. Public reports and packages must exclude personal configuration, workbook data, private paths, secrets and unsanitized diagnostic output.
