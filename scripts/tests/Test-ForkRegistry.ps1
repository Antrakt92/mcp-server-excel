#Requires -Version 7.4
# Run in a separate pwsh process. All network and publisher calls are local stubs.
$ErrorActionPreference = 'Stop'
$root = Join-Path ([IO.Path]::GetTempPath()) "registry-test-$([guid]::NewGuid().ToString('N'))"
$null = New-Item -ItemType Directory -Path $root
$stub = Join-Path $root 'MockPublisher.ps1'
$scriptPath = Join-Path $PSScriptRoot '../Publish-ForkMcpRegistry.ps1'
$repositoryId = 'Antrakt92/mcp-server-excel'
$base = "https://github.com/$repositoryId"
$file = 'ExcelMcp-Antrakt-MCPB-1.0.0-win-x64.mcpb'
$fixture = @{
    data = @{}
    commands = [Collections.Generic.List[string]]::new()
    release = @{id=10; tag_name='v1.0.0'; draft=$false; prerelease=$false; assets=@()}
    head = 'a' * 40
    tree = 'b' * 40
}
function Add-TestAsset([string]$Filename, [string]$Payload) {
    $fixture.data[$Filename] = $Payload
    $sha = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($Payload))).ToLowerInvariant()
    $fixture.release.assets += @{name=$Filename; digest="sha256:$sha"; browser_download_url="$base/releases/download/v1.0.0/$Filename"}
    return $sha
}
function gh {
    if ($args[0] -ne 'api' -or $args[1] -ne "repos/$repositoryId/releases/latest") { throw 'Unexpected GitHub request.' }
    $fixture.release | ConvertTo-Json -Depth 9
}
function git {
    switch ($args[0]) {
        'merge-base' { return }
        'rev-parse' {
            if ($args[-1] -ceq 'refs/tags/v1.0.0^{commit}') { return $fixture.head }
            if ($args[-1] -ceq ($fixture.head + '^{tree}')) { return $fixture.tree }
        }
    }
    throw 'Unexpected git request.'
}
function Invoke-WebRequest([string]$Uri, [int]$TimeoutSec, [string]$OutFile, [switch]$SkipHttpErrorCheck) {
    if ($OutFile) {
        $key = $Uri.Split('/')[-1]
        if (!$fixture.data.ContainsKey($key)) { throw 'Unexpected asset.' }
        [IO.File]::WriteAllText($OutFile, $fixture.data[$key])
        return
    }
    if ($fixture.commands.Contains('publish')) {
        $fixture.reads++
        if ($fixture.reads -eq 1) { return @{StatusCode=503} }
    } elseif (!$fixture.exists) { return @{StatusCode=404} }
    return @{StatusCode=200; Content=($listing | ConvertTo-Json -Depth 9)}
}
function Invoke-RestMethod([string]$Uri, [int]$TimeoutSec) {
    if ($fixture.exists) { return $listing }
    return @{server=@{version='0.9.9'}}
}
function Start-Sleep([int]$Seconds) {}
function Test-RegistryFlow([string]$Expected, [string]$Failure) {
    $fixture.commands.Clear()
    $fixture.reads = 0
    $caught = $null
    try { & $scriptPath -Publisher $stub -Tag 'v1.0.0' -Publish } catch { $caught = $_ }
    if ($caught -and (!$Failure -or $caught.Exception.Message -notlike $Failure)) { throw $caught }
    if (($Failure -and !$caught) -or ($fixture.commands -join ',') -cne $Expected) {
        throw "Unexpected publisher result. Observed $($fixture.commands -join ',')."
    }
}

try {
    @'
$fixture.commands.Add($args[0])
if ($args[0] -eq 'publish') { throw 'Synthetic loss of the publisher reply.' }
'@ | Set-Content -LiteralPath $stub
    $bundleHash = Add-TestAsset $file 'synthetic'
    $listing = @{
        _meta=@{'io.modelcontextprotocol.registry/official'=@{isLatest=$true; status='active'}}
        server=@{
            name="io.github.$repositoryId"
            version='1.0.0'
            repository=@{source='github'; url=$base}
            packages=@(@{registryType='mcpb'; identifier="$base/releases/download/v1.0.0/$file"
                        fileSha256=$bundleHash; transport=@{type='stdio'}})
        }
    }
    $serverHash = Add-TestAsset 'server.json' ($listing.server | ConvertTo-Json -Depth 9)
    $fixtureProof = @{version='1.0.0'; sourceCommit=$fixture.head; sourceTree=$fixture.tree; sourceDirty=$false
        bundle=@{sha256=$bundleHash; registryManifestSHA256=$serverHash}; releaseGate=@{passed=$true}}
    $null = Add-TestAsset 'VERIFICATION-RESULTS.json' ($fixtureProof | ConvertTo-Json)
    $env:GITHUB_EVENT_PATH = Join-Path $root 'event.json'
    @{action='published'; release=$fixture.release} | ConvertTo-Json -Depth 9 | Set-Content -LiteralPath $env:GITHUB_EVENT_PATH
    $env:GITHUB_REPOSITORY = $repositoryId
    $env:GITHUB_ACTIONS = 'true'
    $env:GITHUB_SHA = $fixture.head
    $env:GITHUB_REF = 'refs/tags/v1.0.0'
    $env:GITHUB_EVENT_NAME = 'pull_request'
    Test-RegistryFlow '' 'Publication requires*'
    $env:GITHUB_EVENT_NAME = 'release'
    $env:GITHUB_SHA = 'c' * 40
    Test-RegistryFlow '' 'The event*'
    $env:GITHUB_SHA = $fixture.head
    Test-RegistryFlow 'validate,login,publish,logout'
    if ($fixture.reads -ne 4) { throw 'Expected a retry of the readback pair only.' }
    $fixture.exists = $true
    Test-RegistryFlow 'validate'
    $listing.server.packages[0].fileSha256 = '0' * 64
    Test-RegistryFlow 'validate' 'Registry manifest*'
    $listing.server.packages[0].fileSha256 = $bundleHash
    $fixture.exists = $false
    $env:GITHUB_EVENT_NAME = 'workflow_dispatch'
    $env:GITHUB_REF = 'refs/heads/main'
    Test-RegistryFlow 'validate,login,publish,logout'
    $fixture.release.assets = $fixture.release.assets[0..1]
    $fixtureProof.releaseGate.passed = 'false'
    $null = Add-TestAsset 'VERIFICATION-RESULTS.json' ($fixtureProof | ConvertTo-Json)
    Test-RegistryFlow 'validate' 'Release verification*'
    $fixture.exists = $true
    Test-RegistryFlow 'validate' 'Release verification*'
    Write-Host 'Registry verifier checks passed.'
} finally {
    foreach ($item in 'MockPublisher.ps1', 'event.json') {
        $path = Join-Path $root $item
        if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path }
    }
    [IO.Directory]::Delete($root)
}
