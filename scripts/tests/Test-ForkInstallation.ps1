#Requires -Version 7.4
# All reads (including registry and processes) use in-memory fixtures.
if ($MyInvocation.InvocationName -eq '.') { throw 'Run this test as a standalone script.' }
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$doctor = Join-Path $PSScriptRoot '../check-fork-installation.ps1'
$private = 'PrivateFixtureMarker'
$folder = Join-Path $PSScriptRoot $private
$server = 'Sbroenne.ExcelMcp.McpServer.exe'
$testBuild = '5.22.0+' + ('a' * 40)
$sessionId = [Diagnostics.Process]::GetCurrentProcess().SessionId
$testProcesses = @()
$processError = ''
$doctorOptions = @{}
$manifestChange = $null
$excelClsid = '{00024500-0000-0000-C000-000000000046}'
$files = @{}
$digests = @{}
$checks = 0

function Read-FixtureFile {
    [CmdletBinding()]
    [OutputType([object[]])]
    param([string]$LiteralPath, [switch]$AsByteStream, [switch]$Raw, [string]$Encoding)
    $name = [IO.Path]::GetFileName($LiteralPath)
    if ($name -eq 'SHA256SUMS' -and $Encoding -eq 'ascii') { return $lines }
    if (!$files.ContainsKey($name) -or !$AsByteStream -or !$Raw) { throw "$private file access" }
    return ,$files[$name]
}
function Get-FixtureHash {
    [CmdletBinding()]
    [OutputType([hashtable])]
    param([string]$LiteralPath, [string]$Algorithm)
    if (!$digests.ContainsKey($LiteralPath) -or $Algorithm -ne 'SHA256') { throw "$private executable access" }
    return @{ Hash = $digests[$LiteralPath] }
}
function Get-FixtureProcess {
    [CmdletBinding()]
    [OutputType([object[]])]
    param([string]$Name)
    if ($Name -ne 'Sbroenne.ExcelMcp.McpServer') { throw 'Unexpected process request' }
    if ($processError) { Write-Error -ErrorId $processError -Message "$private process inventory" }
    return $testProcesses
}
function Get-FixtureRegistration {
    [CmdletBinding()]
    param([string]$LiteralPath)
    $value = if ($LiteralPath.EndsWith('LocalServer32')) { $private } else { $excelClsid }
    $key = [pscustomobject]@{ defaultValue = $value }
    $key | Add-Member ScriptMethod GetValue { $this.defaultValue }
    return $key
}

# Scope all mocks to this isolated test script and its calls.
Set-Alias -Scope Local -Name Get-Content -Value Read-FixtureFile
Set-Alias -Scope Local -Name Get-FileHash -Value Get-FixtureHash
Set-Alias -Scope Local -Name Get-Process -Value Get-FixtureProcess
Set-Alias -Scope Local -Name Get-Item -Value Get-FixtureRegistration

function Initialize-FixtureProof {
    $metadata = @{
        schemaVersion = 1; version = '5.22.0'; sourceCommit = 'a' * 40; sourceTree = 'b' * 40
        sourceDirty = $false; runtimeIdentifier = 'win-x64'; repository = 'https://github.com/Antrakt92/mcp-server-excel'
        packages = @(
            @{ file = 'ExcelMcp-Antrakt-MCP-5.22.0-win-x64.zip'; sha256 = '1' * 64; executable = $server; executableSHA256 = '2' * 64 }
            @{ file = 'ExcelMcp-Antrakt-CLI-5.22.0-win-x64.zip'; sha256 = '3' * 64; executable = 'excelcli.exe'; executableSHA256 = '4' * 64 }
        )
    }
    $script:lines = @($metadata.packages | ForEach-Object { "$($_.sha256)  $($_.file)" })
    foreach ($name in 'RELEASE-MANIFEST.json', 'VERIFICATION-RESULTS.json') {
        if ($name -eq 'RELEASE-MANIFEST.json') {
            $metadata.selfContained = $true
            $metadata.singleFile = $true
            if ($manifestChange) { & $manifestChange $metadata }
        }
        if ($name -eq 'VERIFICATION-RESULTS.json') {
            $metadata.packages[0].entryPoint = 'mcp'
            $metadata.packages[1].entryPoint = 'cli'
            $metadata.releaseGate = @{passed = $true}
            $metadata.buildManifestSHA256 = $digest
            if ($mutation) { & $mutation $metadata }
        }
        $files[$name] = [Text.Encoding]::UTF8.GetBytes(($metadata | ConvertTo-Json -Depth 6))
        $digest = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($files[$name]))
        $script:lines += "$digest  $name"
    }
}

function Assert-Doctor([int]$ExitCode, [scriptblock]$Validate) {
    $raw = (& $doctor -Directory $folder @doctorOptions) -join [Environment]::NewLine
    $code = $LASTEXITCODE
    $received = $raw | ConvertFrom-Json
    if ($code -ne $ExitCode -or $raw.Contains($private) -or $received.ok -ne ($ExitCode -eq 0) -or
        !(& $Validate $received)) { throw "Case $checks expected exit $ExitCode, received $code. $raw" }
    $script:checks++
}

$mutation = $null
Initialize-FixtureProof
$mcpPath = Join-Path $folder "mcp/$server"
$cliPath = Join-Path $folder 'cli/excelcli.exe'
$digests[$mcpPath] = '2' * 64
$digests[$cliPath] = '4' * 64
Assert-Doctor 0 { param($r) $r.mcp -eq 'verified' -and $r.cli -eq 'verified' -and $r.mcpHosts.complete -and !$r.mcpHosts.matching }
foreach ($manifestChange in @(
    { param($m) $m.selfContained = $false }
    { param($m) $m.singleFile = $false }
    { param($m) $m.repository = 'https://example.invalid/another' }
)) {
    Initialize-FixtureProof
    Assert-Doctor 2 { param($r) $r.evidence -eq 'unconfirmed' }
}
$manifestChange = $null
Initialize-FixtureProof
$doctorOptions = @{ ExpectedVersion = '5.21.0' }
Assert-Doctor 2 { param($r) $r.evidence -eq 'unexpectedVersion' }
$doctorOptions = @{ ExpectedVersion = '5.22.0' }
Assert-Doctor 0 { param($r) $r.build -ceq $testBuild }
$doctorOptions.McpDirectory = Join-Path $folder 'custom mcp'
$doctorOptions.CliDirectory = Join-Path $folder 'custom cli'
Assert-Doctor 1 { param($r) $r.mcp -eq 'unavailable' -and $r.cli -eq 'unavailable' }
$digests[(Join-Path $doctorOptions.McpDirectory $server)] = '2' * 64
$digests[(Join-Path $doctorOptions.CliDirectory 'excelcli.exe')] = '4' * 64
Assert-Doctor 0 { param($r) $r.mcp -eq 'verified' -and $r.cli -eq 'verified' }
$doctorOptions = @{}
$processError = 'NoProcessFoundForGivenName'
Assert-Doctor 0 { param($r) $r.mcpHosts.complete -and !$r.mcpHosts.matching }
$processError = 'PermissionDenied'
Assert-Doctor 1 { param($r) !$r.mcpHosts.complete }
$processError = ''
$testProcesses = @(
    @{ SessionId = $sessionId; ProductVersion = $testBuild }
    @{ SessionId = $sessionId + 1; ProductVersion = $private }
)
Assert-Doctor 0 { param($r) $r.mcpHosts.matching -eq 1 -and !$r.mcpHosts.mixed }
$testProcesses += @{ SessionId = $sessionId; ProductVersion = '5.21.0+previous' }
Assert-Doctor 1 { param($r) $r.mcpHosts.mixed -and $r.mcpHosts.different -eq 1 }
$testProcesses = @(@{ SessionId = $sessionId; ProductVersion = $null })
Assert-Doctor 1 { param($r) !$r.mcpHosts.complete -and $r.mcpHosts.unknown -eq 1 }
$testProcesses = @(@{ SessionId = $sessionId; ProductVersion = '5.22.0+another' })
Assert-Doctor 1 { param($r) !$r.mcpHosts.mixed -and $r.mcpHosts.different -eq 1 }
$testProcesses = @()
$excelClsid = 'invalid'
Assert-Doctor 1 { param($r) $r.excelCom -eq 'unexpected' }
$digests.Remove($mcpPath)
$digests[$cliPath] = '8' * 64
Assert-Doctor 1 { param($r) $r.cli -eq 'mismatch' -and $r.mcp -eq 'unavailable' }
$digests[$mcpPath] = '2' * 64
$digests[$cliPath] = '4' * 64
$excelClsid = '{00024500-0000-0000-C000-000000000046}'
$lines += $lines[0]
Assert-Doctor 2 { param($r) $r.evidence -eq 'unconfirmed' }
Initialize-FixtureProof
$files['RELEASE-MANIFEST.json'][0] = 0
Assert-Doctor 2 { param($r) $r.evidence -eq 'unconfirmed' }
foreach ($mutation in @(
    { param($m) $m.releaseGate.passed = 'false' }
    { param($m) $m.sourceDirty = $true }
    { param($m) $m.sourceTree = 'd' * 40 }
    { param($m) $m.version = '5.21.0' }
    { param($m) $m.sourceCommit = 'c' * 40 }
    { param($m) $m.buildManifestSHA256 = '0' * 64 }
    { param($m) $m.packages[0].executable = '../another.exe' }
    { param($m) $m.packages[0].sha256 = 'f' * 64 }
    { param($m) $m.packages[1].executableSHA256 = '9' * 64 }
    { param($m) $m.packages[0].entryPoint = 'cli' }
    { param($m) $m.packages[1] = $m.packages[0] }
)) {
    Initialize-FixtureProof
    Assert-Doctor 2 { param($r) $r.evidence -eq 'unconfirmed' }
}
Write-Output "PASS $checks offline installation checks."
