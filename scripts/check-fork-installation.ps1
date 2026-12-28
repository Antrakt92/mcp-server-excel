#Requires -Version 7.4
# Read-only portable install checks. See docs/fork/DOCTOR.md.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Directory,
    [string]$ExpectedVersion,
    [string]$EvidenceDirectory,
    [string]$McpDirectory,
    [string]$CliDirectory
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$serverName = 'Sbroenne.ExcelMcp.McpServer'

function Read-EvidenceFile([string]$Name) {
    $path = Join-Path $EvidenceDirectory $Name
    [byte[]]$bytes = Get-Content -LiteralPath $path -AsByteStream -Raw
    $digest = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
    if ($digest -ne $sums[$Name]) { throw 'Evidence checksum mismatch' }
    # Parse the same bytes whose digest was verified.
    $document = [Text.Json.JsonDocument]::Parse([ReadOnlyMemory[byte]]$bytes)
    try { return $document.RootElement.Clone() } finally { $document.Dispose() }
}

function Get-EvidenceProperty([Text.Json.JsonElement]$Object, [string]$Name) {
    $properties = @($Object.EnumerateObject() | Where-Object Name -CEQ $Name)
    if ($properties.Count -ne 1) { throw 'Expected one property' }
    return $properties[0].Value
}

function Get-ReleaseIdentity($Document) {
    $version = (Get-EvidenceProperty $Document 'version').GetString()
    $commit = (Get-EvidenceProperty $Document 'sourceCommit').GetString()
    $tree = (Get-EvidenceProperty $Document 'sourceTree').GetString()
    if ((Get-EvidenceProperty $Document 'schemaVersion').GetInt32() -ne 1 -or
        (Get-EvidenceProperty $Document 'sourceDirty').GetBoolean() -or
        (Get-EvidenceProperty $Document 'runtimeIdentifier').GetString() -cne 'win-x64' -or
        $version -cnotmatch '\A(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}\z' -or
        $commit -cnotmatch '\A[0-9a-f]{40}\z' -or $tree -cnotmatch '\A[0-9a-f]{40}\z') {
        throw 'Invalid release identity'
    }
    return "$version+$commit/$tree"
}

function Get-ExecutableDigest($Document, $Role, $Executable, [switch]$Receipt) {
    $file = "ExcelMcp-Antrakt-$Role-$version-win-x64.zip"
    $packages = Get-EvidenceProperty $Document 'packages'
    $entries = @($packages.EnumerateArray() | Where-Object { (Get-EvidenceProperty $_ 'file').GetString() -ceq $file })
    if ($packages.GetArrayLength() -ne 2 -or $entries.Count -ne 1 -or
        (Get-EvidenceProperty $entries[0] 'executable').GetString() -cne $Executable -or
        ($Receipt -and (Get-EvidenceProperty $entries[0] 'entryPoint').GetString() -cne $Role.ToLowerInvariant()) -or
        !$sums.ContainsKey($file) -or (Get-EvidenceProperty $entries[0] 'sha256').GetString() -ne $sums[$file]) {
        throw 'Package identity mismatch'
    }
    $digest = (Get-EvidenceProperty $entries[0] 'executableSHA256').GetString()
    if ($digest -notmatch '\A[0-9a-f]{64}\z') { throw 'Invalid executable digest' }
    return $digest
}

function Test-ExecutableDigest($Folder, $Name, $Digest) {
    try {
        $hash = (Get-FileHash -LiteralPath (Join-Path $Folder $Name) -Algorithm SHA256 -ErrorAction Stop).Hash
        if ($hash -eq $Digest) { return 'verified' }
        return 'mismatch'
    } catch { return 'unavailable' }
}

function Get-HostSummary([string]$Build) {
    $counts = [ordered]@{ matching = 0; different = 0; unknown = 0; mixed = $false; complete = $false }
    $versions = [Collections.Generic.HashSet[string]]::new()
    try {
        $session = [Diagnostics.Process]::GetCurrentProcess().SessionId
        $processes = @(Get-Process -Name $serverName -ErrorAction SilentlyContinue -ErrorVariable lookupErrors)
        foreach ($process in $processes) {
            try {
                if ($process.SessionId -ne $session) { continue }
                $product = $process.ProductVersion
                if (!$product) { $counts.unknown++; continue }
                $null = $versions.Add($product)
                if ($product -ceq $Build) { $counts.matching++ } else { $counts.different++ }
            } catch { $counts.unknown++ }
        }
        $counts.mixed = $versions.Count -gt 1
        $counts.complete = !$counts.unknown -and !@($lookupErrors | Where-Object {
            $_.FullyQualifiedErrorId -notlike 'NoProcessFoundForGivenName,*'
        }).Count
    } catch { $counts.complete = $false }
    return $counts
}

function Get-ExcelRegistration {
    try {
        $key = Get-Item -LiteralPath 'Registry::HKEY_CLASSES_ROOT\Excel.Application\CLSID' -ErrorAction Stop
        if ($key.GetValue('') -ne '{00024500-0000-0000-C000-000000000046}') { return 'unexpected' }
        $server = Get-Item -LiteralPath 'Registry::HKEY_CLASSES_ROOT\CLSID\{00024500-0000-0000-C000-000000000046}\LocalServer32' -ErrorAction Stop
        if ($server.GetValue('')) { return 'registered' }
        return 'missing'
    } catch [System.Management.Automation.ItemNotFoundException] { return 'missing' }
    catch { return 'unknown' }
}

try {
    if (!$EvidenceDirectory) { $EvidenceDirectory = Join-Path $Directory 'evidence' }
    if (!$McpDirectory) { $McpDirectory = Join-Path $Directory 'mcp' }
    if (!$CliDirectory) { $CliDirectory = Join-Path $Directory 'cli' }
    $sums = @{}
    foreach ($line in Get-Content -LiteralPath (Join-Path $EvidenceDirectory 'SHA256SUMS') -Encoding ascii) {
        if ($line -notmatch '\A([0-9a-f]{64})  ([a-z0-9._-]+)\z') { throw 'Invalid checksums' }
        $sums.Add($Matches[2], $Matches[1])
    }
    $manifest = Read-EvidenceFile 'RELEASE-MANIFEST.json'
    $proof = Read-EvidenceFile 'VERIFICATION-RESULTS.json'
    $identity = Get-ReleaseIdentity $manifest
    if ($identity -cne (Get-ReleaseIdentity $proof) -or
        (Get-EvidenceProperty $manifest 'repository').GetString() -cne 'https://github.com/Antrakt92/mcp-server-excel' -or
        !(Get-EvidenceProperty $manifest 'singleFile').GetBoolean() -or
        !(Get-EvidenceProperty $manifest 'selfContained').GetBoolean() -or
        (Get-EvidenceProperty $proof 'buildManifestSHA256').GetString() -ne $sums['RELEASE-MANIFEST.json'] -or
        !(Get-EvidenceProperty (Get-EvidenceProperty $proof 'releaseGate') 'passed').GetBoolean()) {
        throw 'Unconfirmed release'
    }
    $build = $identity.Split('/')[0]
    $version = $build.Split('+')[0]
    $mcp = Get-ExecutableDigest -Document $manifest -Role MCP -Executable "$serverName.exe"
    $cli = Get-ExecutableDigest -Document $manifest -Role CLI -Executable 'excelcli.exe'
    if ($mcp -ne (Get-ExecutableDigest -Document $proof -Role MCP -Executable "$serverName.exe" -Receipt) -or
        $cli -ne (Get-ExecutableDigest -Document $proof -Role CLI -Executable 'excelcli.exe' -Receipt)) { throw 'Evidence disagreement' }
} catch {
    [ordered]@{ ok = $false; evidence = 'unconfirmed'; actions = @('Check the three evidence files from one fork release.') } | ConvertTo-Json
    exit 2
}

if ($PSBoundParameters.ContainsKey('ExpectedVersion') -and $version -cne $ExpectedVersion) {
    [ordered]@{ ok = $false; evidence = 'unexpectedVersion'; build = $build; actions = @('Check the selected version and release folder.') } | ConvertTo-Json
    exit 2
}

$result = [ordered]@{
    evidence = 'consistent'
    build = $build
    mcp = Test-ExecutableDigest -Folder $McpDirectory -Name "$serverName.exe" -Digest $mcp
    cli = Test-ExecutableDigest -Folder $CliDirectory -Name 'excelcli.exe' -Digest $cli
    excelCom = Get-ExcelRegistration
    mcpHosts = Get-HostSummary $build
    actions = @()
}
if ($result.mcp -ne 'verified' -or $result.cli -ne 'verified') {
    $result.actions += 'Check both paths and extract the verified ZIPs into fresh folders before switching.'
}
if ($result.excelCom -ne 'registered') { $result.actions += 'Check desktop Excel installation and COM registration.' }
if ($result.mcpHosts.different) { $result.actions += 'Check client paths. Hand over open work before reconnecting older or different hosts.' }
if (!$result.mcpHosts.complete) { $result.actions += 'Host inventory incomplete. Check server identity in the intended client.' }
$result.ok = !$result.actions.Count
$result.actions += 'Verify the intended connection with file_read list before using a workbook.'
$result | ConvertTo-Json -Depth 4
if (!$result.ok) { exit 1 }
exit 0
