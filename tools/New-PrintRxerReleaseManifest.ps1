[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$OutputDirectory,

    [Parameter(Mandatory = $true)]
    [string[]]$ArtifactPaths,

    [string]$ManifestPrefix = 'printRxer-release'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot

if (-not (Test-Path -LiteralPath $OutputDirectory)) {
    throw "Output directory not found: $OutputDirectory"
}

$resolvedOutputDirectory = (Resolve-Path -LiteralPath $OutputDirectory).Path
$manifestPath = Join-Path $resolvedOutputDirectory ($ManifestPrefix + '-manifest.json')
$hashPath = Join-Path $resolvedOutputDirectory ($ManifestPrefix + '-SHA256SUMS.txt')
$repoCommit = $null

function Get-RelativeOutputPath {
    param(
        [string]$BasePath,
        [string]$TargetPath
    )

    $baseUri = New-Object System.Uri(($BasePath.TrimEnd('\') + '\'))
    $targetUri = New-Object System.Uri($TargetPath)
    return [System.Uri]::UnescapeDataString($baseUri.MakeRelativeUri($targetUri).ToString().Replace('/', '\'))
}

try {
    $repoCommit = (git -C $repoRoot rev-parse HEAD 2>$null).Trim()
} catch {
    $repoCommit = $null
}

$artifacts = foreach ($path in $ArtifactPaths | Select-Object -Unique) {
    if (-not (Test-Path -LiteralPath $path)) {
        throw "Artifact not found: $path"
    }

    $resolvedPath = (Resolve-Path -LiteralPath $path).Path
    $item = Get-Item -LiteralPath $resolvedPath
    $hash = Get-FileHash -LiteralPath $resolvedPath -Algorithm SHA256
    [pscustomobject]@{
        FileName = $item.Name
        RelativePath = Get-RelativeOutputPath -BasePath $resolvedOutputDirectory -TargetPath $resolvedPath
        SizeBytes = [int64]$item.Length
        LastWriteTimeUtc = $item.LastWriteTimeUtc.ToString('o')
        SHA256 = $hash.Hash.ToLowerInvariant()
    }
}

$manifest = [pscustomobject]@{
    GeneratedAtUtc = [DateTime]::UtcNow.ToString('o')
    GitCommit = if ([string]::IsNullOrWhiteSpace($repoCommit)) { $null } else { $repoCommit }
    ArtifactCount = @($artifacts).Count
    Artifacts = @($artifacts)
}

$manifest | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $manifestPath -Encoding UTF8
@($artifacts | ForEach-Object { '{0} *{1}' -f $_.SHA256, $_.FileName }) | Set-Content -LiteralPath $hashPath -Encoding ASCII

Write-Host "Release manifest: $manifestPath"
Write-Host "SHA256 sums: $hashPath"
