[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InstallerPath,

    [string]$ManifestPath,
    [string]$ExtractDirectory,
    [string]$ReportPath,
    [switch]$AllowCurrentConfig,
    [switch]$AllowCurrentRecipients,
    [switch]$AllowNonDistributionAuditBundle,
    [switch]$KeepExtractedFiles
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($ReportPath)) {
    $reportDirectory = Join-Path $repoRoot 'bin\logs'
    $ReportPath = Join-Path $reportDirectory ("Test-PrintRxerInstallerExtraction-report-{0}.json" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
}

if ([string]::IsNullOrWhiteSpace($ExtractDirectory)) {
    $ExtractDirectory = Join-Path $repoRoot ("tmp\installer-extract-" + (Get-Date -Format 'yyyyMMdd-HHmmss'))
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

function Test-RelativePath {
    param(
        [string]$Root,
        [string]$RelativePath
    )

    return Test-Path -LiteralPath (Join-Path $Root $RelativePath)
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

$checks = New-Object System.Collections.Generic.List[object]
$resolvedInstallerPath = (Resolve-Path -LiteralPath $InstallerPath).Path
$resolvedExtractDirectory = [System.IO.Path]::GetFullPath($ExtractDirectory)

if (Test-Path -LiteralPath $resolvedExtractDirectory) {
    Remove-Item -LiteralPath $resolvedExtractDirectory -Recurse -Force
}
New-Item -ItemType Directory -Path $resolvedExtractDirectory -Force | Out-Null

try {
    $process = Start-Process -FilePath $resolvedInstallerPath -ArgumentList @('--extract-only', $resolvedExtractDirectory, '--overwrite', '--quiet') -PassThru -Wait -WindowStyle Hidden
    Add-Check $checks 'InstallerProcess' $resolvedInstallerPath ($process.ExitCode -eq 0) ("Exit code: {0}" -f $process.ExitCode)

    foreach ($requiredPath in @(
        'tools\Install-PrintRxer.ps1',
        'tools\Uninstall-PrintRxer.ps1',
        'tools\Test-PrintRxerInstalledState.ps1',
        'tools\Test-PrintRxerUninstallState.ps1',
        'tools\Test-PrintRxerReleaseManifest.ps1',
        'tools\Run-PrintRxerAgentHidden.vbs',
        'config\printrxer.settings.sample.json',
        'config\printrxer.settings.production.sample.json',
        'data\recipients.sample.csv',
        'bin\PrintRxer.Agent.exe',
        'bin\native\x64\PrintRxerPortMonitor.dll',
        'README.md',
        'UNINSTALL.md',
        'docs\RELEASE-CHECKLIST.md',
        'docs\OPERATIONS-RUNBOOK.md'
    )) {
        Add-Check $checks 'ExtractedRequiredFile' $requiredPath (Test-RelativePath -Root $resolvedExtractDirectory -RelativePath $requiredPath) 'Required extracted installer file should be present.'
    }

    Add-Check $checks 'ExtractedLiveConfig' 'config\printrxer.settings.json' ($AllowCurrentConfig -or -not (Test-RelativePath -Root $resolvedExtractDirectory -RelativePath 'config\printrxer.settings.json')) 'Live workstation config should not be embedded unless explicitly allowed.'
    Add-Check $checks 'ExtractedLiveRecipients' 'data\recipients.csv' ($AllowCurrentRecipients -or -not (Test-RelativePath -Root $resolvedExtractDirectory -RelativePath 'data\recipients.csv')) 'Live recipient data should not be embedded unless explicitly allowed.'

    $hasAuditMarker = Test-RelativePath -Root $resolvedExtractDirectory -RelativePath 'NON-DISTRIBUTION-AUDIT-BUNDLE.md'
    Add-Check $checks 'ExtractedAuditMarker' 'NON-DISTRIBUTION-AUDIT-BUNDLE.md' ($AllowNonDistributionAuditBundle -or -not $hasAuditMarker) 'Non-distribution audit marker should appear only when explicitly allowed.'
    if ($AllowNonDistributionAuditBundle) {
        Add-Check $checks 'ExtractedAuditMarkerAllowed' 'NON-DISTRIBUTION-AUDIT-BUNDLE.md' $hasAuditMarker 'Allowed audit installer extraction should carry the audit marker.'
    }

    if (-not [string]::IsNullOrWhiteSpace($ManifestPath)) {
        $manifestVerifier = Join-Path $PSScriptRoot 'Test-PrintRxerReleaseManifest.ps1'
        $manifestReportPath = [System.IO.Path]::ChangeExtension($ReportPath, '.manifest.json')
        $manifestArguments = @(
            '-NoProfile',
            '-ExecutionPolicy', 'Bypass',
            '-File', $manifestVerifier,
            '-ManifestPath', (Resolve-Path -LiteralPath $ManifestPath).Path,
            '-PackageRoot', $resolvedExtractDirectory,
            '-ReportPath', $manifestReportPath
        )
        if ($AllowCurrentConfig) { $manifestArguments += '-AllowCurrentConfig' }
        if ($AllowCurrentRecipients) { $manifestArguments += '-AllowCurrentRecipients' }
        if ($AllowNonDistributionAuditBundle) { $manifestArguments += '-AllowNonDistributionAuditBundle' }

        $powershellExe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
        & $powershellExe $manifestArguments
        Add-Check $checks 'ManifestVerification' $ManifestPath ($LASTEXITCODE -eq 0) ("Manifest verifier exit code: {0}; report: {1}" -f $LASTEXITCODE, $manifestReportPath)
    }

    $fileCount = @(Get-ChildItem -LiteralPath $resolvedExtractDirectory -Recurse -File -Force).Count
    Add-Check $checks 'ExtractedFileCount' $resolvedExtractDirectory ($fileCount -gt 0) ("Extracted file count: {0}" -f $fileCount)
} finally {
    if (-not $KeepExtractedFiles -and (Test-Path -LiteralPath $resolvedExtractDirectory)) {
        Remove-Item -LiteralPath $resolvedExtractDirectory -Recurse -Force -ErrorAction SilentlyContinue
    }
}

$failed = @($checks | Where-Object { $_.Status -eq 'Failed' })
$parent = Split-Path -Parent $ReportPath
if (-not [string]::IsNullOrWhiteSpace($parent)) {
    New-Item -ItemType Directory -Path $parent -Force | Out-Null
}

[pscustomobject]@{
    Tool = 'Test-PrintRxerInstallerExtraction'
    GeneratedAt = (Get-Date).ToString('o')
    InstallerPath = $resolvedInstallerPath
    ManifestPath = $ManifestPath
    ExtractDirectory = $resolvedExtractDirectory
    ExtractDirectoryRetained = [bool]$KeepExtractedFiles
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
