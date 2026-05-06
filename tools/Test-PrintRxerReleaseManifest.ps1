[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$ManifestPath,

    [string]$PackageRoot,
    [string]$ReportPath,
    [switch]$AllowCurrentConfig,
    [switch]$AllowCurrentRecipients,
    [switch]$AllowNonDistributionAuditBundle
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($ReportPath)) {
    $reportDirectory = Join-Path $repoRoot 'bin\logs'
    $ReportPath = Join-Path $reportDirectory ("Test-PrintRxerReleaseManifest-report-{0}.json" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
}

function Add-Check {
    param(
        [System.Collections.Generic.List[object]]$Checks,
        [string]$Component,
        [string]$Name,
        [bool]$Passed,
        [string]$Details
    )

    $Checks.Add([pscustomobject]@{
        Component = $Component
        Name = $Name
        Status = if ($Passed) { 'Passed' } else { 'Failed' }
        Details = $Details
    }) | Out-Null
}

function Get-RelativePath {
    param(
        [string]$BasePath,
        [string]$TargetPath
    )

    $baseUri = [System.Uri]::new(($BasePath.TrimEnd('\') + '\'))
    $targetUri = [System.Uri]::new($TargetPath)
    return [System.Uri]::UnescapeDataString($baseUri.MakeRelativeUri($targetUri).ToString()).Replace('/', '\')
}

function Normalize-ManifestPath {
    param([string]$Path)
    return ($Path -replace '/', '\').TrimStart('\')
}

function Test-EntryPresent {
    param(
        [string[]]$Entries,
        [string]$RelativePath
    )

    $normalized = Normalize-ManifestPath -Path $RelativePath
    return [bool]($Entries | Where-Object { [string]::Equals((Normalize-ManifestPath -Path $_), $normalized, [System.StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1)
}

function Get-ZipEntries {
    param([string]$ZipPath)

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($ZipPath)
    try {
        return @($zip.Entries | Where-Object { -not [string]::IsNullOrWhiteSpace($_.Name) } | ForEach-Object { $_.FullName.Replace('/', '\') })
    } finally {
        $zip.Dispose()
    }
}

function Get-OptionalPropertyValue {
    param(
        [object]$Object,
        [string]$Name
    )

    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property) {
        return $null
    }

    return $property.Value
}

$checks = New-Object System.Collections.Generic.List[object]
$resolvedManifestPath = (Resolve-Path -LiteralPath $ManifestPath).Path
$manifestDirectory = Split-Path -Parent $resolvedManifestPath
$manifest = Get-Content -LiteralPath $resolvedManifestPath -Raw | ConvertFrom-Json

Add-Check $checks 'Manifest' $resolvedManifestPath $true 'Manifest file was loaded.'

$artifactEntries = @()
$manifestArtifacts = Get-OptionalPropertyValue -Object $manifest -Name 'Artifacts'
if ($manifestArtifacts) {
    $artifactEntries = @($manifestArtifacts)
}

foreach ($artifact in $artifactEntries) {
    $artifactRelativePath = if ($artifact.RelativePath) { [string]$artifact.RelativePath } else { [string]$artifact.FileName }
    $artifactPath = Join-Path $manifestDirectory $artifactRelativePath
    $artifactExists = Test-Path -LiteralPath $artifactPath
    Add-Check $checks 'Artifact' $artifactRelativePath $artifactExists 'Artifact listed in the manifest should exist beside the manifest output directory.'
    if ($artifactExists -and $artifact.SHA256) {
        $actualHash = (Get-FileHash -LiteralPath $artifactPath -Algorithm SHA256).Hash.ToLowerInvariant()
        $expectedHash = ([string]$artifact.SHA256).ToLowerInvariant()
        Add-Check $checks 'ArtifactHash' $artifactRelativePath ([string]::Equals($actualHash, $expectedHash, [System.StringComparison]::OrdinalIgnoreCase)) ("Expected {0}; found {1}." -f $expectedHash, $actualHash)
    }

    if ($artifactExists -and ([System.IO.Path]::GetExtension($artifactPath) -ieq '.zip')) {
        $zipEntries = Get-ZipEntries -ZipPath $artifactPath
        foreach ($requiredPath in @(
            'tools\Install-PrintRxer.ps1',
            'tools\Uninstall-PrintRxer.ps1',
            'tools\Test-PrintRxerInstalledState.ps1',
            'tools\Test-PrintRxerUninstallState.ps1',
            'tools\Test-PrintRxerReleaseManifest.ps1',
            'tools\Test-PrintRxerInstallerExtraction.ps1',
            'tools\Test-PrintRxerReleaseGate.ps1',
            'tools\Test-PrintRxerInstallPreflight.ps1',
            'tools\Test-PrintRxerFailureModes.ps1',
            'tools\New-PrintRxerSupportBundle.ps1',
            'tools\New-PrintRxerRecipientGovernanceReport.ps1',
            'config\printrxer.settings.sample.json',
            'config\printrxer.settings.production.sample.json',
            'data\recipients.sample.csv',
            'bin\PrintRxer.Agent.exe',
            'bin\native\x64\PrintRxerPortMonitor.dll',
            'bin\driver-package\PrintRxer XPS Driver\PrintRxerXpsDrv.inf',
            'bin\driver-package\PrintRxer XPS Driver\printrxerxpsdrv.cat',
            'bin\driver-package\PrintRxer XPS Driver\amd64\PrintRxerXpsDrv.gpd',
            'README.md',
            'UNINSTALL.md',
            'docs\HSE-PILOT-READINESS-CHECKLIST.md',
            'docs\RELEASE-CHECKLIST.md',
            'docs\OPERATIONS-RUNBOOK.md'
        )) {
            $isDriverPackagePath = $requiredPath.StartsWith('bin\driver-package\', [System.StringComparison]::OrdinalIgnoreCase)
            Add-Check $checks 'ZipRequiredFile' $requiredPath (($AllowNonDistributionAuditBundle -and $isDriverPackagePath) -or (Test-EntryPresent -Entries $zipEntries -RelativePath $requiredPath)) 'Required release-bundle entry should be present.'
        }

        $hasAuditMarker = Test-EntryPresent -Entries $zipEntries -RelativePath 'NON-DISTRIBUTION-AUDIT-BUNDLE.md'
        Add-Check $checks 'ZipAuditMarker' 'NON-DISTRIBUTION-AUDIT-BUNDLE.md' ($AllowNonDistributionAuditBundle -or -not $hasAuditMarker) 'Non-distribution audit bundle marker should appear only when explicitly allowed.'
        if ($AllowNonDistributionAuditBundle) {
            Add-Check $checks 'ZipAuditMarkerAllowed' 'NON-DISTRIBUTION-AUDIT-BUNDLE.md' $hasAuditMarker 'Allowed non-distribution audit bundles should carry the audit marker.'
        }
        Add-Check $checks 'ZipLiveConfig' 'config\printrxer.settings.json' ($AllowCurrentConfig -or -not (Test-EntryPresent -Entries $zipEntries -RelativePath 'config\printrxer.settings.json')) 'Live workstation config should not be packaged unless explicitly allowed.'
        Add-Check $checks 'ZipLiveRecipients' 'data\recipients.csv' ($AllowCurrentRecipients -or -not (Test-EntryPresent -Entries $zipEntries -RelativePath 'data\recipients.csv')) 'Live recipient data should not be packaged unless explicitly allowed.'
    }
}

$manifestPackageRoot = Get-OptionalPropertyValue -Object $manifest -Name 'PackageRoot'
if ([string]::IsNullOrWhiteSpace($PackageRoot) -and $manifestPackageRoot) {
    $PackageRoot = [string]$manifestPackageRoot
}

if (-not [string]::IsNullOrWhiteSpace($PackageRoot)) {
    $resolvedPackageRoot = (Resolve-Path -LiteralPath $PackageRoot).Path
    Add-Check $checks 'PackageRoot' $resolvedPackageRoot (Test-Path -LiteralPath $resolvedPackageRoot) 'Package root should exist.'

    $packageFiles = @()
    $manifestPackageFiles = Get-OptionalPropertyValue -Object $manifest -Name 'PackageFiles'
    if ($manifestPackageFiles) {
        $packageFiles = @($manifestPackageFiles)
    }

    foreach ($packageFile in $packageFiles) {
        $relativePath = Normalize-ManifestPath -Path ([string]$packageFile.RelativePath)
        $packagePath = Join-Path $resolvedPackageRoot $relativePath
        $packageFileExists = Test-Path -LiteralPath $packagePath
        Add-Check $checks 'PackageFile' $relativePath $packageFileExists 'Package file listed in manifest should exist.'
        if ($packageFileExists -and $packageFile.SHA256) {
            $actualHash = (Get-FileHash -LiteralPath $packagePath -Algorithm SHA256).Hash.ToLowerInvariant()
            $expectedHash = ([string]$packageFile.SHA256).ToLowerInvariant()
            Add-Check $checks 'PackageFileHash' $relativePath ([string]::Equals($actualHash, $expectedHash, [System.StringComparison]::OrdinalIgnoreCase)) ("Expected {0}; found {1}." -f $expectedHash, $actualHash)
        }
    }

    $actualPackageEntries = @(Get-ChildItem -LiteralPath $resolvedPackageRoot -Recurse -File -Force | ForEach-Object { Get-RelativePath -BasePath $resolvedPackageRoot -TargetPath $_.FullName })
    foreach ($requiredPath in @(
        'tools\Install-PrintRxer.ps1',
        'config\printrxer.settings.sample.json',
        'bin\PrintRxer.Agent.exe'
    )) {
        Add-Check $checks 'PackageRequiredFile' $requiredPath (Test-EntryPresent -Entries $actualPackageEntries -RelativePath $requiredPath) 'Required package-root file should be present.'
    }

    Add-Check $checks 'PackageLiveConfig' 'config\printrxer.settings.json' ($AllowCurrentConfig -or -not (Test-EntryPresent -Entries $actualPackageEntries -RelativePath 'config\printrxer.settings.json')) 'Live workstation config should not be present unless explicitly allowed.'
    Add-Check $checks 'PackageLiveRecipients' 'data\recipients.csv' ($AllowCurrentRecipients -or -not (Test-EntryPresent -Entries $actualPackageEntries -RelativePath 'data\recipients.csv')) 'Live recipient data should not be present unless explicitly allowed.'
    $hasAuditMarker = Test-EntryPresent -Entries $actualPackageEntries -RelativePath 'NON-DISTRIBUTION-AUDIT-BUNDLE.md'
    Add-Check $checks 'PackageAuditMarker' 'NON-DISTRIBUTION-AUDIT-BUNDLE.md' ($AllowNonDistributionAuditBundle -or -not $hasAuditMarker) 'Non-distribution audit bundle marker should appear only when explicitly allowed.'
    if ($AllowNonDistributionAuditBundle) {
        Add-Check $checks 'PackageAuditMarkerAllowed' 'NON-DISTRIBUTION-AUDIT-BUNDLE.md' $hasAuditMarker 'Allowed non-distribution audit bundles should carry the audit marker.'
    }
}

$failed = @($checks | Where-Object { $_.Status -eq 'Failed' })
$parent = Split-Path -Parent $ReportPath
if (-not [string]::IsNullOrWhiteSpace($parent)) {
    New-Item -ItemType Directory -Path $parent -Force | Out-Null
}

[pscustomobject]@{
    Tool = 'Test-PrintRxerReleaseManifest'
    GeneratedAt = (Get-Date).ToString('o')
    ManifestPath = $resolvedManifestPath
    PackageRoot = $PackageRoot
    AllowCurrentConfig = [bool]$AllowCurrentConfig
    AllowCurrentRecipients = [bool]$AllowCurrentRecipients
    AllowNonDistributionAuditBundle = [bool]$AllowNonDistributionAuditBundle
    Passed = $failed.Count -eq 0
    Checks = @($checks.ToArray())
} | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $ReportPath -Encoding UTF8

foreach ($check in $checks) {
    $prefix = if ($check.Status -eq 'Passed') { 'PASS' } else { 'FAIL' }
    Write-Host ("[{0}] {1}: {2}" -f $prefix, $check.Component, $check.Name)
}

Write-Host "Report: $ReportPath"

if ($failed.Count -gt 0) {
    exit 1
}
