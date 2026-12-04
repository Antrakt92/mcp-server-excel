# Contributing

## Report a problem

Use the [issue templates](https://github.com/Antrakt92/mcp-server-excel/issues/new/choose)
for an Excel or CLI bug, an MCP connection problem, or a feature request. Include
the release version, your entry point, what you expected and what happened. Use a
small synthetic workbook when it helps explain the problem.

Report suspected vulnerabilities through the [private reporting form](https://github.com/Antrakt92/mcp-server-excel/security/advisories/new).
See the [security policy](SECURITY.md) for scope and reporting details. Keep customer
workbooks, credentials, connection strings and private paths out of public issues,
pull requests and test artifacts.

## Send a pull request

1. [Fork this repository](https://github.com/Antrakt92/mcp-server-excel/fork),
   clone your copy and create a feature branch. If you have write access, you
   can create a feature branch directly in this repository.
2. Follow the [development guide](docs/CONTRIBUTING.md#getting-started) for the
   pinned SDK, native prerequisites and pre-commit setup. Run focused local checks
   and include the results in your pull request. Excel-dependent checks need a
   Windows desktop with Excel.
3. Push your branch and open a pull request against
   [`Antrakt92/mcp-server-excel` → `main`](https://github.com/Antrakt92/mcp-server-excel/tree/main).
   Describe the problem, the change and how you verified it.

For repository rules see [AGENTS.md](AGENTS.md). For packaging see
[fork build and verification](docs/fork/BUILD.md). Preserve the original
[MIT license](LICENSE) and [upstream attribution](FORK-NOTICE.md).
