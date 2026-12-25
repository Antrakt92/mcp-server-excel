# Contributing to Excel MCP for Windows

A small example someone else can repeat is especially useful here. A report that shows
what Excel actually saved can help as much as a patch.

## Report a problem

| What happened? | Where to start |
| --- | --- |
| Excel returned the wrong value, changed a file or failed to close | [Excel or CLI bug](https://github.com/Antrakt92/mcp-server-excel/issues/new?template=bug_report.yml) |
| The tools are missing, the client disconnected or setup failed | [MCP connection issue](https://github.com/Antrakt92/mcp-server-excel/issues/new?template=mcp_server_issue.yml) |
| A workflow is missing | [Feature request](https://github.com/Antrakt92/mcp-server-excel/issues/new?template=feature_request.yml) |
| The behavior could have a security impact | [Report privately](https://github.com/Antrakt92/mcp-server-excel/security/advisories/new) · [Security policy](SECURITY.md) |

Include the **fork version**, package (MCP ZIP, MCPB or CLI), client, Windows
and Excel versions. Describe the starting workbook, actions, expected result,
actual result and whether the file changed on disk. Try a new blank file or
the [sample workbook](https://excelmcp-antrakt.vercel.app/quickstart/#first-audit).

If a connection dropped after a write, [check the original operation](docs/fork/RECOVERY.md#when-an-mcp-connection-closes)
before trying again. Say whether the controller changed and whether Excel stayed open.
Keep customer workbooks, credentials, connection strings, private paths and raw logs
out of issues, pull requests and test artifacts.

## Send a pull request

1. [Fork this repository](https://github.com/Antrakt92/mcp-server-excel/fork) or use a feature branch if you have write access. Target [Antrakt92/mcp-server-excel `main`](https://github.com/Antrakt92/mcp-server-excel/tree/main).
2. Follow the [development guide](docs/CONTRIBUTING.md#getting-started) for the pinned SDK, native dependencies and Git hooks. Read the [project rules](AGENTS.md) and the guidance for the area you change.
3. Keep the patch focused. For a fix, reproduce the failure first, then verify the result through the affected entry points. For a save or export, inspect the output after reopening it.
4. Include the commands and results, any checks you could not run, and the independent review outcome. Add a [changeset](.changeset/README.md) for user-visible changes. For internal, documentation, test or CI changes, request the `skip-changelog` label.

## Pick a first contribution

- **No Excel installation?** Check the [setup guide](https://excelmcp-antrakt.vercel.app/quickstart/), improve a confusing example, or add an Excel-free test. See the [test guide](tests/README.md).
- **Have desktop Excel on Windows?** Verify a small workbook workflow on a disposable copy. Run native checks sequentially. Confirm both the workbook result and cleanup of the test session.
- **Working on packages?** Follow the [fork build and acceptance guide](docs/fork/BUILD.md). Keep fork notes separate from upstream release metadata.

Preserve the [MIT license](LICENSE) and [upstream attribution](FORK-NOTICE.md).
