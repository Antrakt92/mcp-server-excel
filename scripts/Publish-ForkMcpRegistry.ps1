#Requires -Version 7.4
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidatePattern('^v(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)$')]
    [string]$Tag,

    [Parameter(Mandatory)]
    [string]$Publisher,

    [switch]$Publish
)

$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $true
$repository = 'Antrakt92/mcp-server-excel'
$repositoryUrl = "https://github.com/$repository"
$registry = 'https://registry.modelcontextprotocol.io'
$name = 'io.github.Antrakt92/mcp-server-excel'
$version = $Tag.Substring(1)
$bundleName = "ExcelMcp-Antrakt-MCPB-$version-win-x64.mcpb"
$publisherPath = (Resolve-Path -LiteralPath $Publisher).Path

$automatic = $env:GITHUB_EVENT_NAME -ceq 'release'
if ($Publish) {
    $manual = $env:GITHUB_EVENT_NAME -ceq 'workflow_dispatch' -and $env:GITHUB_REF -ceq 'refs/heads/main'
    if ($env:GITHUB_ACTIONS -cne 'true' -or $env:GITHUB_REPOSITORY -cne $repository -or
            -not ($manual -or ($automatic -and $env:GITHUB_REF -ceq "refs/tags/$Tag"))) {
        throw 'Publication requires a stable release on the fork or a manual dispatch on main.'
    }
}

$release = gh api "repos/$repository/releases/latest" | ConvertFrom-Json
if ($release.tag_name -cne $Tag -or $release.draft -or $release.prerelease) {
    throw "Select the latest stable fork release. GitHub reports '$($release.tag_name)'."
}
$commit = git rev-parse --verify "refs/tags/$Tag^{commit}"
git merge-base --is-ancestor $commit HEAD
if ($Publish -and $automatic) {
    $event = Get-Content -LiteralPath $env:GITHUB_EVENT_PATH -Raw | ConvertFrom-Json
    if ($event.action -cne 'published' -or $event.release.id -ne $release.id -or
            $event.release.tag_name -cne $Tag -or $env:GITHUB_SHA -cne $commit) {
        throw 'The event, latest GitHub release and tagged commit must agree.'
    }
}

function Receive-ReleaseAsset([string]$Filename) {
    $asset = @($release.assets | Where-Object name -CEQ $Filename)
    $url = "$repositoryUrl/releases/download/$Tag/$Filename"
    if ($asset.Count -ne 1 -or $asset[0].browser_download_url -cne $url -or
            $asset[0].digest -cnotmatch '^sha256:[a-f0-9]{64}$') {
        throw "The release does not provide the expected asset and SHA-256 for '$Filename'."
    }

    $path = Join-Path $tempDirectory $Filename
    Invoke-WebRequest -Uri $url -TimeoutSec 120 -OutFile $path
    $hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
    if ("sha256:$hash" -cne $asset[0].digest) {
        throw "Downloaded '$Filename' differs from the GitHub release digest."
    }
    return @{ Path = $path; Url = $url; Hash = $hash }
}

function Test-Manifest($Server) {
    if ($Server.name -cne $name -or $Server.version -cne $version -or
            $Server.repository.source -cne 'github' -or $Server.repository.url -cne $repositoryUrl -or
            @($Server.packages).Count -ne 1 -or $Server.packages[0].registryType -cne 'mcpb' -or
            $Server.packages[0].identifier -cne $bundle.Url -or $Server.packages[0].fileSha256 -cne $bundle.Hash -or
            $Server.packages[0].transport.type -cne 'stdio' -or $null -ne $Server.remotes) {
        throw 'Registry manifest does not describe the verified local Windows bundle.'
    }
}

function Test-RegistryListing($Document) {
    Test-Manifest $Document.server
    $metadata = $Document._meta.'io.modelcontextprotocol.registry/official'
    if ($metadata.status -cne 'active' -or $metadata.isLatest -ne $true) {
        throw "Registry did not return the verified release as its active latest version."
    }
}

$tempDirectory = (New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) "excel-mcp-registry-$([guid]::NewGuid().ToString('N'))")).FullName
try {
    $manifest = Receive-ReleaseAsset 'server.json'
    $bundle = Receive-ReleaseAsset $bundleName
    Test-Manifest (Get-Content -LiteralPath $manifest.Path -Raw | ConvertFrom-Json)
    & $publisherPath validate $manifest.Path

    if ($Publish) {
        $proof = Get-Content -LiteralPath (Receive-ReleaseAsset 'VERIFICATION-RESULTS.json').Path -Raw | ConvertFrom-Json
        if ($proof.version -cne $version -or $proof.sourceCommit -cne $commit -or
                $proof.sourceTree -cne (git rev-parse "$commit^{tree}") -or $proof.sourceDirty -isnot [bool] -or
                $proof.sourceDirty -or $proof.bundle.sha256 -cne $bundle.Hash -or
                $proof.bundle.registryManifestSHA256 -cne $manifest.Hash -or
                $proof.releaseGate.passed -isnot [bool] -or !$proof.releaseGate.passed) {
            throw 'Release verification does not cover this tagged source, manifest and bundle.'
        }
    }

    $versionsUrl = "$registry/v0.1/servers/$([Uri]::EscapeDataString($name))/versions"
    $exactUrl = "$versionsUrl/$version"
    $prior = Invoke-WebRequest -Uri $exactUrl -TimeoutSec 25 -SkipHttpErrorCheck
    if ($prior.StatusCode -eq 200) {
        Test-RegistryListing ($prior.Content | ConvertFrom-Json)
        Test-RegistryListing (Invoke-RestMethod -Uri "$versionsUrl/latest" -TimeoutSec 25)
        Write-Host "Registry already serves the verified latest release $Tag."
        return
    }
    if ($prior.StatusCode -ne 404) { throw "Registry preflight returned HTTP $($prior.StatusCode)." }
    $current = Invoke-RestMethod -Uri "$versionsUrl/latest" -TimeoutSec 25
    if ([version]$current.server.version -ge [version]$version) {
        throw 'The latest Registry version is equal to or newer than the requested release.'
    }
    if (-not $Publish) {
        Write-Host "Verified GitHub release $Tag. Registry currently serves $($current.server.version)."
        return
    }

    # Reconcile a possible newer release before taking the one publishing action.
    $latestRelease = gh api "repos/$repository/releases/latest" | ConvertFrom-Json
    if ($latestRelease.id -ne $release.id -or $latestRelease.tag_name -cne $Tag) {
        throw 'The latest stable release changed during verification.'
    }
    & $publisherPath login github-oidc
    try {
        try {
            & $publisherPath publish $manifest.Path
        } catch {
            Write-Warning 'Publisher returned an error. Reconcile public state before retrying.'
        }

        for ($attempt = 0; $attempt -lt 12; $attempt++) {
            if ($attempt) { Start-Sleep -Seconds 5 }
            try {
                $exact = Invoke-WebRequest -Uri $exactUrl -TimeoutSec 15 -SkipHttpErrorCheck
                $latest = Invoke-WebRequest -Uri "$versionsUrl/latest" -TimeoutSec 15 -SkipHttpErrorCheck
            } catch {
                Write-Warning 'Registry readback unavailable. Retrying reads only.'
                continue
            }
            foreach ($response in $exact, $latest) {
                if ($response.StatusCode -notin 200,404,429 -and $response.StatusCode -lt 500) {
                    throw "Registry readback returned HTTP $($response.StatusCode)."
                }
            }
            if ($exact.StatusCode -ne 200 -or $latest.StatusCode -ne 200) { continue }
            $current = $latest.Content | ConvertFrom-Json
            if ($current.server.version -cne $version) { continue }
            Test-RegistryListing ($exact.Content | ConvertFrom-Json)
            Test-RegistryListing $current
            Write-Host "Registry serves $Tag as the active latest release. SHA-256: $($bundle.Hash)"
            return
        }
        throw "Registry publication of $Tag is unconfirmed. Reconcile '$exactUrl' before retrying."
    } finally {
        & $publisherPath logout
    }
} finally {
    foreach ($filename in 'server.json', $bundleName, 'VERIFICATION-RESULTS.json') {
        $path = Join-Path $tempDirectory $filename
        if (Test-Path -LiteralPath $path -PathType Leaf) { Remove-Item -LiteralPath $path }
    }
    Remove-Item -LiteralPath $tempDirectory
}
