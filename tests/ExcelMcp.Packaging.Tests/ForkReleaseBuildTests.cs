using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using Xunit;
using static Sbroenne.ExcelMcp.Tests.Infrastructure.PackagingScriptTestHelper;

namespace Sbroenne.ExcelMcp.Packaging.Tests;

[Collection("Sequential")]
[Trait("RequiresExcel", "false")]
[Trait("Category", "Integration")]
[Trait("Feature", "Packaging")]
[Trait("Speed", "Fast")]
public sealed class ForkReleaseBuildTests
{
    private static string Builder => Path.Combine(RepoRoot, "scripts", "Build-ForkRelease.ps1");

    [Fact]
    public void GlamaListing_IdentifiesOnlyTheForkOwner()
    {
        using var listing = JsonDocument.Parse(File.ReadAllBytes(Path.Combine(RepoRoot, "glama.json")));
        var metadata = listing.RootElement;
        Assert.Equal("https://glama.ai/mcp/schemas/server.json", metadata.GetProperty("$schema").GetString());
        Assert.Equal("Antrakt92", Assert.Single(metadata.GetProperty("maintainers").EnumerateArray()).GetString());
    }

    [Fact(Timeout = 30000)]
    public async Task ForkBundle_UsesExactLocalExecutableAndBindsRegistryDownload()
    {
        const string version = "5.4.0";
        const string executableName = "Sbroenne.ExcelMcp.McpServer.exe";
        const string entryPoint = "server/" + executableName;
        const string bundleName = "ExcelMcp-Antrakt-MCPB-5.4.0-win-x64.mcpb";
        const string repository = "https://github.com/Antrakt92/mcp-server-excel";
        var sandbox = CreateSandbox("fork-mcpb");
        try
        {
            var executable = Path.Combine(sandbox, executableName);
            var originalBytes = new byte[] { 0x4d, 0x5a, 0x30, 0x1f };
            File.WriteAllBytes(executable, originalBytes);
            var helpers = Path.Combine(RepoRoot, "scripts", "PackageHelpers.ps1")
                .Replace("'", "''", StringComparison.Ordinal);
            var builder = Builder.Replace("'", "''", StringComparison.Ordinal);
            var root = RepoRoot.Replace("'", "''", StringComparison.Ordinal);
            var runner = Path.Combine(sandbox, "bundle.ps1");
            File.WriteAllText(runner, $$"""
                $ErrorActionPreference = 'Stop'
                Set-StrictMode -Version Latest
                . '{{helpers}}'
                $tokens = $null; $errors = $null
                $ast = [Management.Automation.Language.Parser]::ParseFile('{{builder}}', [ref]$tokens, [ref]$errors)
                if ($errors.Count) { throw 'Builder parse failed.' }
                foreach ($name in @('New-ForkZip', 'New-ForkMcpBundle')) {
                    $node = $ast.Find({ param($candidate)
                        $candidate -is [Management.Automation.Language.FunctionDefinitionAst] -and $candidate.Name -eq $name
                    }, $true)
                    . ([scriptblock]::Create($node.Extent.Text))
                }
                $root = '{{root}}'
                $Version = '{{version}}'
                $repository = '{{repository}}'
                $stamp = [DateTimeOffset]::Parse('2026-01-02T12:00:00Z')
                $release = Join-Path $PSScriptRoot 'release'
                [IO.Directory]::CreateDirectory($release) | Out-Null
                $bundle = New-ForkMcpBundle $PSScriptRoot $release (Join-Path $PSScriptRoot '{{executableName}}')
                Write-PackageJson (Join-Path $PSScriptRoot 'bundle.json') $bundle
                """);
            var result = await RunPowerShellFileAsync(runner, [], timeoutMs: 20000);
            Assert.True(result.ExitCode == 0, result.CombinedOutput);
            var release = Path.Combine(sandbox, "release");
            var bundlePath = Path.Combine(release, bundleName);
            var registryPath = Path.Combine(release, "server.json");
            var bundleBytes = File.ReadAllBytes(bundlePath);
            var registryBytes = File.ReadAllBytes(registryPath);
            var bundleHash = Convert.ToHexStringLower(SHA256.HashData(bundleBytes));
            using var zip = ZipFile.OpenRead(bundlePath);
            Assert.Equal(new[] { "FORK-NOTICE.md", "LICENSE", "icon-512.png", "manifest.json", entryPoint },
                zip.Entries.Select(entry => entry.FullName).Order(StringComparer.Ordinal));
            using var runtime = zip.GetEntry(entryPoint)!.Open();
            using var payload = new MemoryStream();
            runtime.CopyTo(payload);
            Assert.Equal(originalBytes, payload.ToArray());
            using var manifestStream = zip.GetEntry("manifest.json")!.Open();
            using var manifest = JsonDocument.Parse(manifestStream);
            var extension = manifest.RootElement;
            Assert.Equal("0.3", extension.GetProperty("manifest_version").GetString());
            Assert.Equal("excel-mcp-antrakt", extension.GetProperty("name").GetString());
            Assert.Equal(version, extension.GetProperty("version").GetString());
            Assert.Equal(repository, extension.GetProperty("repository").GetProperty("url").GetString());
            Assert.Equal("win32", Assert.Single(extension.GetProperty("compatibility").GetProperty("platforms").EnumerateArray()).GetString());
            var server = extension.GetProperty("server");
            Assert.Equal("binary", server.GetProperty("type").GetString());
            Assert.Equal(entryPoint, server.GetProperty("entry_point").GetString());
            var config = server.GetProperty("mcp_config");
            Assert.Equal("${__dirname}/" + entryPoint, config.GetProperty("command").GetString());
            Assert.Empty(config.GetProperty("args").EnumerateArray());
            Assert.Equal("off", config.GetProperty("env").GetProperty("EXCELMCP_TELEMETRY_MODE").GetString());
            using var registry = JsonDocument.Parse(registryBytes);
            Assert.Equal("io.github.Antrakt92/mcp-server-excel", registry.RootElement.GetProperty("name").GetString());
            Assert.Equal(version, registry.RootElement.GetProperty("version").GetString());
            Assert.Equal(repository, registry.RootElement.GetProperty("repository").GetProperty("url").GetString());
            const string homepage = "https://excelmcp-antrakt.vercel.app/";
            Assert.Equal(homepage, extension.GetProperty("homepage").GetString());
            Assert.Equal(homepage, registry.RootElement.GetProperty("websiteUrl").GetString());
            var icon = Assert.Single(registry.RootElement.GetProperty("icons").EnumerateArray());
            Assert.Equal(homepage + "icon.png", icon.GetProperty("src").GetString());
            Assert.Equal("image/png", icon.GetProperty("mimeType").GetString());
            Assert.Equal("96x96", Assert.Single(icon.GetProperty("sizes").EnumerateArray()).GetString());
            var package = Assert.Single(registry.RootElement.GetProperty("packages").EnumerateArray());
            Assert.Equal("mcpb", package.GetProperty("registryType").GetString());
            Assert.Equal($"{repository}/releases/download/v{version}/{bundleName}", package.GetProperty("identifier").GetString());
            Assert.Equal(bundleHash, package.GetProperty("fileSha256").GetString());
            Assert.Equal("stdio", package.GetProperty("transport").GetProperty("type").GetString());
            using var record = JsonDocument.Parse(File.ReadAllBytes(Path.Combine(sandbox, "bundle.json")));
            var receipt = record.RootElement;
            Assert.Equal(bundleName, receipt.GetProperty("file").GetString());
            Assert.Equal(bundleBytes.LongLength, receipt.GetProperty("bytes").GetInt64());
            Assert.Equal(bundleHash, receipt.GetProperty("sha256").GetString());
            Assert.Equal(entryPoint, receipt.GetProperty("executable").GetString());
            Assert.Equal(Convert.ToHexStringLower(SHA256.HashData(originalBytes)), receipt.GetProperty("executableSHA256").GetString());
            Assert.Equal("server.json", receipt.GetProperty("registryManifestFile").GetString());
            Assert.Equal(Convert.ToHexStringLower(SHA256.HashData(registryBytes)), receipt.GetProperty("registryManifestSHA256").GetString());
        }
        finally { DeleteDirectoryIfExists(sandbox); }
    }

    [Fact(Timeout = 30000)]
    public async Task UpstreamVersion_FollowsCommittedRegistryMetadataAcrossSourceChanges()
    {
        var sandbox = CreateSandbox("fork-upstream-version");
        try
        {
            var runner = Path.Combine(sandbox, "upstream-version.ps1");
            var builder = Builder.Replace("'", "''", StringComparison.Ordinal);
            var helpers = Path.Combine(RepoRoot, "scripts", "PackageHelpers.ps1")
                .Replace("'", "''", StringComparison.Ordinal);
            File.WriteAllText(runner, $$"""
                $ErrorActionPreference = 'Stop'
                Set-StrictMode -Version Latest
                . '{{helpers}}'
                $root = Join-Path $PSScriptRoot 'repo'
                $manifestDirectory = Join-Path $root 'src/ExcelMcp.McpServer/.mcp'
                [IO.Directory]::CreateDirectory($manifestDirectory) | Out-Null
                $manifest = Join-Path $manifestDirectory 'server.json'
                $tokens = $null; $errors = $null
                $ast = [Management.Automation.Language.Parser]::ParseFile('{{builder}}', [ref]$tokens, [ref]$errors)
                if ($errors.Count) { throw 'Builder parse failed.' }
                foreach ($name in @('Read-ForkGit', 'Get-ForkUpstreamVersion')) {
                    $node = $ast.Find({ param($candidate)
                        $candidate -is [Management.Automation.Language.FunctionDefinitionAst] -and $candidate.Name -eq $name
                    }, $true)
                    . ([scriptblock]::Create($node.Extent.Text))
                }
                $null = Read-ForkGit @('init', '--quiet')
                $null = Read-ForkGit @('config', 'core.hooksPath', (Join-Path $PSScriptRoot 'no-hooks'))
                $null = Read-ForkGit @('config', 'user.name', 'Fork Release Fixture')
                $null = Read-ForkGit @('config', 'user.email', 'fork-fixture@example.invalid')
                $null = Read-ForkGit @('config', 'commit.gpgsign', 'false')
                function Set-Version([string]$Version) {
                    Write-PackageJson $manifest ([ordered]@{
                        name = 'io.github.sbroenne/mcp-server-excel'
                        version = $Version
                    })
                }
                Set-Version '9.8.7'
                $null = Read-ForkGit @('add', '.')
                $null = Read-ForkGit @('commit', '--quiet', '-m', 'upstream base')
                $base = Read-ForkGit @('rev-parse', 'HEAD')
                Set-Version '9.8.8'
                Write-Output "DIRTY: $(Get-ForkUpstreamVersion $base)"
                $null = Read-ForkGit @('commit', '--quiet', '-am', 'sync upstream')
                $synced = Read-ForkGit @('rev-parse', 'HEAD')
                Write-Output "SYNCED: $(Get-ForkUpstreamVersion $synced)"
                Write-Output "REPRODUCED: $(Get-ForkUpstreamVersion $base)"
                """);
            var result = await RunPowerShellFileAsync(runner, [], timeoutMs: 20000);
            Assert.True(result.ExitCode == 0, result.CombinedOutput);
            Assert.Contains("DIRTY: 9.8.7", result.CombinedOutput, StringComparison.Ordinal);
            Assert.Contains("SYNCED: 9.8.8", result.CombinedOutput, StringComparison.Ordinal);
            Assert.Contains("REPRODUCED: 9.8.7", result.CombinedOutput, StringComparison.Ordinal);
        }
        finally
        {
            foreach (var file in Directory.EnumerateFiles(sandbox, "*", SearchOption.AllDirectories))
                File.SetAttributes(file, FileAttributes.Normal);
            DeleteDirectoryIfExists(sandbox);
        }
    }

    [Theory(Timeout = 45000)]
    [InlineData("conflicting-lightweight", true)]
    [InlineData("conflicting-annotated", true)]
    [InlineData("conflicting-clean", true)]
    [InlineData("matching-lightweight", false)]
    [InlineData("matching-annotated", false)]
    [InlineData("absent", false)]
    public async Task VersionTagAdmission_RejectsDifferentSourceBeforeDirtyCheckAndAllowsExactHead(
        string tagCase, bool conflict)
    {
        var sandbox = CreateSandbox("fork-version-tag");
        try
        {
            var runner = Path.Combine(sandbox, "admission.ps1");
            var builder = Builder.Replace("'", "''", StringComparison.Ordinal);
            var helpers = Path.Combine(RepoRoot, "scripts", "PackageHelpers.ps1")
                .Replace("'", "''", StringComparison.Ordinal);
            File.WriteAllText(runner, $$"""
                $ErrorActionPreference = 'Stop'
                Set-StrictMode -Version Latest
                . '{{helpers}}'
                $fixture = Join-Path $PSScriptRoot 'repo'
                $scripts = Join-Path $fixture 'scripts'
                [IO.Directory]::CreateDirectory($scripts) | Out-Null
                Copy-Item -LiteralPath '{{builder}}' -Destination (Join-Path $scripts 'Build-ForkRelease.ps1')
                Copy-Item -LiteralPath '{{helpers}}' -Destination (Join-Path $scripts 'PackageHelpers.ps1')
                function Git {
                    param([string[]]$Arguments)
                    (Invoke-PackageCommand $fixture 'git' $Arguments -TimeoutSeconds 10).Trim()
                }
                $null = Git -Arguments @('init', '--quiet')
                $null = Git -Arguments @('config', 'core.hooksPath', (Join-Path $PSScriptRoot 'no-hooks'))
                $null = Git -Arguments @('config', 'user.name', 'Fork Release Fixture')
                $null = Git -Arguments @('config', 'user.email', 'fork-fixture@example.invalid')
                $null = Git -Arguments @('config', 'commit.gpgsign', 'false')
                $null = Git -Arguments @('config', 'tag.gpgsign', 'false')
                $payload = Join-Path $fixture 'payload.txt'
                [IO.File]::WriteAllText($payload, 'committed source')
                $null = Git -Arguments @('add', '.')
                $null = Git -Arguments @('commit', '--quiet', '-m', 'initial fixture source')
                $tagCase = '{{tagCase}}'
                if ($tagCase -ne 'absent') {
                    if ($tagCase.EndsWith('annotated')) {
                        $null = Git -Arguments @('tag', '-a', 'v3.0.1', '-m', 'fixture release')
                    } else {
                        $null = Git -Arguments @('tag', 'v3.0.1')
                    }
                }
                if ($tagCase.StartsWith('conflicting')) {
                    $null = Git -Arguments @('commit', '--quiet', '--allow-empty', '-m', 'later source')
                    if ($tagCase -ne 'conflicting-clean') {
                        [IO.File]::WriteAllText($payload, 'uncommitted sentinel')
                    }
                }
                $headBefore = Git -Arguments @('rev-parse', 'HEAD')
                $refsBefore = Git -Arguments @('show-ref')
                $statusBefore = Git -Arguments @('status', '--porcelain=v1', '--untracked-files=normal')
                $payloadBefore = [IO.File]::ReadAllText($payload)
                $outsideSentinel = Join-Path $PSScriptRoot 'sentinel.txt'
                [IO.File]::WriteAllText($outsideSentinel, 'preserve prior evidence')
                $output = Join-Path $PSScriptRoot 'release'
                $missingSdk = Join-Path $PSScriptRoot 'must-not-run-dotnet.exe'
                $failure = $null
                try {
                    & (Join-Path $scripts 'Build-ForkRelease.ps1') -Version '3.0.1' `
                        -OutputDirectory $output -DotNetExecutable $missingSdk
                } catch {
                    $failure = $_.Exception.Message
                }
                if ($null -eq $failure) { throw 'Builder unexpectedly accepted the missing SDK.' }
                if ([IO.Path]::Exists($output)) { throw 'Admission failure created release output.' }
                if ([IO.File]::ReadAllText($outsideSentinel) -cne 'preserve prior evidence' -or
                    [IO.File]::ReadAllText($payload) -cne $payloadBefore) { throw 'Admission changed sentinel evidence.' }
                if ((Git -Arguments @('rev-parse', 'HEAD')) -cne $headBefore -or
                    (Git -Arguments @('show-ref')) -cne $refsBefore -or
                    (Git -Arguments @('status', '--porcelain=v1', '--untracked-files=normal')) -cne $statusBefore) {
                    throw 'Admission changed source, refs, or checkout state.'
                }
                Write-Output "ADMISSION-ERROR: $failure"
                Write-Output 'PASS source, refs, sentinels, and absent release output preserved'
                """);
            var result = await RunPowerShellFileAsync(runner, [], timeoutMs: 30000);
            Assert.True(result.ExitCode == 0, result.CombinedOutput);
            Assert.Contains("PASS source, refs, sentinels, and absent release output preserved",
                result.CombinedOutput, StringComparison.Ordinal);
            if (conflict)
            {
                Assert.Contains("Version 3.0.1 is already tagged at", result.CombinedOutput, StringComparison.Ordinal);
                Assert.DoesNotContain("Release source is dirty", result.CombinedOutput, StringComparison.Ordinal);
                Assert.DoesNotContain("must-not-run-dotnet.exe", result.CombinedOutput, StringComparison.Ordinal);
            }
            else
            {
                Assert.Contains("must-not-run-dotnet.exe", result.CombinedOutput, StringComparison.Ordinal);
                Assert.DoesNotContain("already tagged at", result.CombinedOutput, StringComparison.Ordinal);
            }
        }
        finally
        {
            foreach (var file in Directory.EnumerateFiles(sandbox, "*", SearchOption.AllDirectories))
            {
                File.SetAttributes(file, FileAttributes.Normal);
            }
            DeleteDirectoryIfExists(sandbox);
        }
    }

    [Theory(Timeout = 30000)]
    [InlineData(null, "Pass -Version explicitly")]
    [InlineData("invalid", "valid package version")]
    [InlineData("2.5.4-preview", "stable three-part numeric version")]
    [InlineData("05.13.1", "without leading zeros")]
    public async Task InvalidVersion_RejectsBeforeSdkOrBuild(string? version, string expectedError)
    {
        var sandbox = CreateSandbox("fork-invalid-version");
        var output = Path.Combine(sandbox, "release");
        try
        {
            List<string> args = ["-OutputDirectory", output, "-DotNetExecutable",
                Path.Combine(sandbox, "must-not-run-dotnet.exe")];
            if (version is not null)
                args.AddRange(["-Version", version]);

            var result = await RunPowerShellFileAsync(Builder, args.ToArray(), timeoutMs: 15000);
            Assert.NotEqual(0, result.ExitCode);
            Assert.Contains(expectedError, result.CombinedOutput, StringComparison.Ordinal);
            Assert.False(Directory.Exists(output));
            Assert.Empty(Directory.GetFileSystemEntries(sandbox));
        }
        finally { DeleteDirectoryIfExists(sandbox); }
    }

    [Fact(Timeout = 30000)]
    public async Task SourceTreeOutput_RejectsAndPreservesSentinel()
    {
        var output = Path.Combine(RepoRoot, "src", $"fork-output-safety-{Guid.NewGuid():N}");
        Directory.CreateDirectory(output);
        var sentinel = Path.Combine(output, "sentinel.txt");
        File.WriteAllText(sentinel, "retained source sentinel");
        try
        {
            var result = await RunPowerShellFileAsync(Builder,
                ["-Version", "2.5.4", "-OutputDirectory", output,
                 "-DotNetExecutable", Path.Combine(output, "must-not-run-dotnet.exe")], timeoutMs: 15000);
            Assert.NotEqual(0, result.ExitCode);
            Assert.Contains("Unsafe package output directory", result.CombinedOutput, StringComparison.Ordinal);
            Assert.Equal("retained source sentinel", File.ReadAllText(sentinel));
            Assert.Equal(sentinel, Assert.Single(Directory.GetFileSystemEntries(output)));
        }
        finally { DeleteDirectoryIfExists(output); }
    }

    [Fact(Timeout = 30000)]
    public async Task ExistingFinalOutput_RejectsAndPreservesSentinel()
    {
        var sandbox = CreateSandbox("fork-existing-output");
        var output = Path.Combine(sandbox, "release");
        Directory.CreateDirectory(output);
        var sentinel = Path.Combine(output, "sentinel.txt");
        File.WriteAllText(sentinel, "last verified release");
        try
        {
            var result = await RunPowerShellFileAsync(Builder,
                ["-Version", "2.5.4", "-OutputDirectory", output,
                 "-DotNetExecutable", Path.Combine(sandbox, "must-not-run-dotnet.exe")], timeoutMs: 15000);
            Assert.NotEqual(0, result.ExitCode);
            Assert.Contains("Use a new release output directory", result.CombinedOutput, StringComparison.Ordinal);
            Assert.Equal("last verified release", File.ReadAllText(sentinel));
            Assert.Equal(sentinel, Assert.Single(Directory.GetFileSystemEntries(output)));
            Assert.Equal(output, Assert.Single(Directory.GetFileSystemEntries(sandbox)));
        }
        finally { DeleteDirectoryIfExists(sandbox); }
    }

    [Fact(Timeout = 45000)]
    public async Task SourceGuard_RejectsWorktreeAndCommittedChangesWithoutTouchingOutput()
    {
        var sandbox = CreateSandbox("fork-source-guard");
        try
        {
            var runner = Path.Combine(sandbox, "guard.ps1");
            var builder = Builder.Replace("'", "''", StringComparison.Ordinal);
            var helpers = Path.Combine(RepoRoot, "scripts", "PackageHelpers.ps1")
                .Replace("'", "''", StringComparison.Ordinal);
            File.WriteAllText(runner, $$"""
                $ErrorActionPreference = 'Stop'
                Set-StrictMode -Version Latest
                . '{{helpers}}'
                $tokens = $null; $errors = $null
                $ast = [Management.Automation.Language.Parser]::ParseFile('{{builder}}', [ref]$tokens, [ref]$errors)
                if ($errors.Count) { throw 'Builder parse failed.' }
                foreach ($name in @('Read-ForkGit', 'Assert-ForkSourceUnchanged')) {
                    $functions = @($ast.FindAll({ param($node)
                        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
                    }, $true))
                    if ($functions.Count -ne 1) { throw "Expected exactly one product function: $name" }
                    . ([scriptblock]::Create($functions[0].Extent.Text))
                }
                $root = Join-Path $PSScriptRoot 'repo'
                [IO.Directory]::CreateDirectory($root) | Out-Null
                $null = Read-ForkGit -GitArguments @('init', '--quiet')
                $null = Read-ForkGit -GitArguments @('config', 'core.hooksPath', (Join-Path $PSScriptRoot 'no-hooks'))
                $payload = Join-Path $root 'payload.txt'
                [IO.File]::WriteAllText($payload, 'original')
                $null = Read-ForkGit -GitArguments @('add', 'payload.txt')
                $commitArgs = @('-c', 'commit.gpgsign=false', '-c', 'user.name=Fork Release Fixture',
                    '-c', 'user.email=fork-fixture@example.invalid', 'commit', '--quiet', '-m')
                $null = Read-ForkGit -GitArguments ($commitArgs + 'initial')
                $commit = Read-ForkGit -GitArguments @('rev-parse', 'HEAD')
                $tree = Read-ForkGit -GitArguments @('rev-parse', 'HEAD^{tree}')
                $sourceStatus = Read-ForkGit -GitArguments @('status', '--porcelain=v1', '--untracked-files=normal')
                Assert-ForkSourceUnchanged
                $output = Join-Path $PSScriptRoot 'release'
                [IO.Directory]::CreateDirectory($output) | Out-Null
                $sentinel = Join-Path $output 'sentinel.txt'
                [IO.File]::WriteAllText($sentinel, 'verified prior output')
                function Assert-SourceChangeRejected {
                    $rejected = $false
                    try { Assert-ForkSourceUnchanged }
                    catch {
                        if ($_.Exception.Message -notlike '*Source changed during packaging; release output was not installed.*') { throw }
                        $rejected = $true
                    }
                    if (-not $rejected) { throw 'Changed source was accepted.' }
                    if ([IO.File]::ReadAllText($sentinel) -cne 'verified prior output' -or
                        @(Get-ChildItem -LiteralPath $output -Force).Count -ne 1) { throw 'Prior output changed.' }
                }
                [IO.File]::WriteAllText($payload, 'uncommitted change')
                Assert-SourceChangeRejected
                [IO.File]::WriteAllText($payload, 'original')
                Assert-ForkSourceUnchanged
                $null = Read-ForkGit -GitArguments ($commitArgs + @('new revision', '--allow-empty'))
                Assert-SourceChangeRejected
                Write-Output 'PASS clean source, worktree change, restored content, and changed HEAD guard'
                """);
            var result = await RunPowerShellFileAsync(runner, [], timeoutMs: 30000);
            Assert.True(result.ExitCode == 0, result.CombinedOutput);
            Assert.Contains("PASS clean source, worktree change, restored content, and changed HEAD guard",
                result.CombinedOutput, StringComparison.Ordinal);
        }
        finally
        {
            // Git object files are read-only on Windows; normalize only this owned fixture.
            foreach (var file in Directory.EnumerateFiles(sandbox, "*", SearchOption.AllDirectories))
            {
                File.SetAttributes(file, FileAttributes.Normal);
            }
            DeleteDirectoryIfExists(sandbox);
        }
    }

    [Fact(Timeout = 30000)]
    public async Task VersionMetadata_RequiresExactSourceCommit()
    {
        var sandbox = CreateSandbox("fork-version-metadata");
        try
        {
            var runner = Path.Combine(sandbox, "metadata.ps1");
            var builder = Builder.Replace("'", "''", StringComparison.Ordinal);
            File.WriteAllText(runner, $$"""
                $ErrorActionPreference = 'Stop'
                Set-StrictMode -Version Latest
                $tokens = $null; $errors = $null
                $ast = [Management.Automation.Language.Parser]::ParseFile('{{builder}}', [ref]$tokens, [ref]$errors)
                if ($errors.Count) { throw 'Builder parse failed.' }
                $guards = @($ast.FindAll({ param($node)
                    $node -is [Management.Automation.Language.IfStatementAst] -and
                    $node.Clauses[0].Item1.Extent.Text.Contains('$metadata.FileVersion')
                }, $true))
                if ($guards.Count -ne 1) { throw 'Expected exactly one executable metadata guard.' }
                $guard = [scriptblock]::Create($guards[0].Extent.Text)
                $Version = '3.0.1'
                $assemblyVersion = "$Version.0"
                $commit = '0123456789012345678901234567890123456789'
                $component = @{ Name = 'Synthetic' }
                $cases = @(
                    @{ Name='matching'; File=$assemblyVersion; Product="$Version+$commit"; Reject=$false },
                    @{ Name='wrong-commit'; File=$assemblyVersion; Product="$Version+ffffffffffffffffffffffffffffffffffffffff"; Reject=$true },
                    @{ Name='missing-stamp'; File=$assemblyVersion; Product=$Version; Reject=$true },
                    @{ Name='extra-suffix'; File=$assemblyVersion; Product="$Version+$commit.extra"; Reject=$true },
                    @{ Name='wrong-file-version'; File='3.0.0.0'; Product="$Version+$commit"; Reject=$true },
                    @{ Name='wrong-product-version'; File=$assemblyVersion; Product="3.0.0+$commit"; Reject=$true },
                    @{ Name='empty-product-version'; File=$assemblyVersion; Product=''; Reject=$true }
                )
                foreach ($case in $cases) {
                    $metadata = [pscustomobject]@{ FileVersion=$case.File; ProductVersion=$case.Product }
                    $rejected = $false
                    try { & $guard }
                    catch {
                        if ($_.Exception.Message -notlike '*incorrect release version metadata.*') { throw }
                        $rejected = $true
                    }
                    if ($rejected -ne $case.Reject) { throw "Unexpected metadata admission for $($case.Name)." }
                }
                Write-Output "PASS exact source commit metadata cases=$($cases.Count)"
                """);
            var result = await RunPowerShellFileAsync(runner, [], timeoutMs: 20000);
            Assert.True(result.ExitCode == 0, result.CombinedOutput);
            Assert.Contains("PASS exact source commit metadata cases=7", result.CombinedOutput, StringComparison.Ordinal);
        }
        finally { DeleteDirectoryIfExists(sandbox); }
    }

}
