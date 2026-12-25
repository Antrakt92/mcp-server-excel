# Excel MCP 5.19.0 dependencies

Changes since 5.18.0. NuGet entries are central package pins, including new
transitive pins. The npm entries are resolved versions for direct tooling
and selected fixes. The portable packages contain the .NET runtime. Users
of the Windows downloads do not need the development SDK or video tooling.

| Scope | Component | 5.18.0 | 5.19.0 |
| --- | --- | --- | --- |
| Build | .NET SDK | 10.0.404 | 11.0.101 |
| NuGet | `Azure.Core` | 1.65.0 | 1.65.1 |
| NuGet | `MartinCostello.Logging.XUnit` | 0.7.1 | 0.7.2 |
| NuGet | `MessagePack`, `MessagePack.Annotations` | 3.1.12 | 3.1.13 |
| NuGet | `Microsoft.Bcl.AsyncInterfaces`, `Microsoft.Extensions.Caching.Abstractions`, `Microsoft.Extensions.Configuration`, `Microsoft.Extensions.Configuration.Binder`, `Microsoft.Extensions.Configuration.EnvironmentVariables`, `Microsoft.Extensions.Diagnostics`, `Microsoft.Extensions.Diagnostics.Abstractions`, `Microsoft.Extensions.FileProviders.Abstractions`, `Microsoft.Extensions.Hosting`, `Microsoft.Extensions.Hosting.Abstractions`, `Microsoft.Extensions.Logging.Configuration`, `Microsoft.Extensions.Options.ConfigurationExtensions`, `System.Memory.Data`, `System.Numerics.Tensors`, `System.Security.Cryptography.ProtectedData`, `System.Text.Encoding.CodePages`, `System.Threading.RateLimiting` | 11.0.0 | 11.0.1 |
| NuGet | `Microsoft.Bcl.Cryptography` | No central pin | 11.0.1 |
| NuGet | `Microsoft.CodeAnalysis.Analyzers`, `Microsoft.CodeAnalysis.CSharp` | 5.9.0 | 5.13.0 |
| NuGet | `Microsoft.Extensions.AI`, `Microsoft.Extensions.AI.Abstractions`, `Microsoft.Extensions.Resilience` | 11.0.1 | 11.1.0 |
| NuGet | `Microsoft.Identity.Client`, `Microsoft.Identity.Client.Extensions.Msal` | 4.92.0 | 4.94.0 |
| NuGet | `Microsoft.IdentityModel.Abstractions` | 8.23.0 | 8.26.0 |
| NuGet | `Microsoft.NET.StringTools` | 18.12.2 | 18.13.1 |
| NuGet | `Microsoft.Net.Compilers.Toolset` | No central pin | 5.13.0 |
| NuGet | `Microsoft.VisualStudio.Threading.Only` | 18.12.1 | 18.13.4 |
| NuGet | `Microsoft.VisualStudio.Validation` | No central pin | 18.7.19 |
| NuGet | `ModelContextProtocol` | 2.4.1 | 2.5.0 |
| NuGet | `Nerdbank.MessagePack` | 1.4.104 | 1.4.108 |
| NuGet | `OpenTelemetry.PersistentStorage.Abstractions`, `OpenTelemetry.PersistentStorage.FileSystem` | 1.2.0 | 1.3.0 |
| NuGet | `System.ClientModel` | 1.17.0 | 1.18.0 |
| NuGet | `System.Collections.Immutable`, `System.Reflection.Metadata` | 10.0.15 | 11.0.1 |
| NuGet | `xunit.analyzers` | 2.3.0 | 2.4.0 |
| Changesets | `@changesets/changelog-github` | 1.0.1 | 2.0.1 |
| Changesets | `@changesets/cli` | 3.0.3 | 3.2.0 |
| VS Code | `@types/node` | 26.6.11 | 26.6.12 |
| VS Code | `@types/vscode` | 1.146.0 | 1.150.0 |
| VS Code | `minimatch` | 11.0.10 | 11.0.22 |
| VS Code | `oxlint` | 1.96.0 | 1.99.0 |
| VS Code | `typescript` | 7.0.2 | 7.1.2 |
| VS Code | `vitest` | 5.1.1 | 5.1.2 |
| Intro video | `hono` | 4.13.16 | 4.13.28 |
| Intro video | `hyperframes` | 0.9.87 | 0.10.69 |
| Intro video | `undici` | 7.30.1 | 8.13.0 |
| Briefing video | `hono` | 4.13.16 | 4.13.28 |
| Briefing video | `hyperframes` | 0.9.87 | 0.10.69 |
| Briefing video | `undici` | 7.30.1 | 8.13.0 |
| Docs | `mkdocs-material` | 9.8.2 | 9.8.3 |
| Evaluations | `Pillow` | 13.0.0 | Removed |

The Changesets config schema moved from 4.0.1 to 4.1.0.
The VS Code packaging requirement for `@vscode/vsce` moved from `^4.1.0`
to `^4.1.1` with the `minimatch` override above. The briefing project dropped
its `undici` 7.30.1 override. The CLI RPC compatibility test covers the
MessagePack 3.x formatter used by the current StreamJsonRpc package.

## Pinned workflow revisions

| Action | Previous commit | New commit |
| --- | --- | --- |
| `actions/upload-pages-artifact` | `fc324d3547104276b827a68afc52ff2a11cc49c9` | `184611a949513b20f61dfa428290541c8711cfdf` |
| `azure/login` | `a641126d1b8aa4d1fa005f4f92df94a3a4c4c906` | `dd104cccd42cbd608de2c6d3d0c5822097a29b4e` |
| `github/gh-aw/actions/setup` | `8320375318b28229673a6b518c5208d774f7f30c` | `3b881d0d905b233d6051ea3db0b5b96578eb94f5` |

The new release check reuses the repository pins for `actions/checkout`
and `actions/setup-python`. See the [fork changelog](CHANGELOG.md) for user changes.
