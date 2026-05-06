[CmdletBinding()]
param(
    [string]$OutputDirectory,
    [string]$BundleName,
    [switch]$IncludeCurrentConfig = $true,
    [switch]$IncludeCurrentRecipients = $true,
    [switch]$SkipBuild,
    [switch]$AllowUnsignedDriverPackageForAudit
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$releaseNamingScript = Join-Path $PSScriptRoot 'PrintRxer.ReleaseNaming.ps1'
. $releaseNamingScript

if ([string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory = Join-Path $repoRoot 'bin\deployment'
}
if ([string]::IsNullOrWhiteSpace($BundleName)) {
    $BundleName = Get-PrintRxerDeploymentBundleName
    if ($AllowUnsignedDriverPackageForAudit -and $BundleName -notmatch 'non-distribution|audit') {
        $BundleName += '-NON-DISTRIBUTION-AUDIT'
    }
} elseif ($AllowUnsignedDriverPackageForAudit -and $BundleName -notmatch 'non-distribution|audit') {
    throw "-AllowUnsignedDriverPackageForAudit requires a BundleName containing 'non-distribution' or 'audit'."
}

$bundleRoot = Join-Path $OutputDirectory $BundleName
$zipPath = Join-Path $OutputDirectory ($BundleName + '.zip')
$driverPackageRoot = Join-Path $repoRoot 'bin\driver-package\PrintRxer XPS Driver'
$manifestScript = Join-Path $PSScriptRoot 'New-PrintRxerReleaseManifest.ps1'

function Copy-StagedFile {
    param(
        [string]$SourcePath,
        [string]$DestinationRoot,
        [string]$RelativePath
    )

    $destinationPath = Join-Path $DestinationRoot $RelativePath
    $destinationDirectory = Split-Path -Parent $destinationPath
    New-Item -ItemType Directory -Path $destinationDirectory -Force | Out-Null
    Copy-Item -LiteralPath $SourcePath -Destination $destinationPath -Force
}

if (-not $SkipBuild) {
    & (Join-Path $PSScriptRoot 'Build-PrintRxerAgent.ps1')
    & (Join-Path $PSScriptRoot 'Build-PrintRxerPortMonitor.ps1')
}

$requiredFiles = @(
    'tools\Install-PrintRxer.ps1',
    'tools\Install-PrintRxerAgent.ps1',
    'tools\Install-PrintRxerPortMonitor.ps1',
    'tools\Install-PrintRxerDriver.ps1',
    'tools\Install-PrintRxerQueue.ps1',
    'tools\Uninstall-PrintRxer.ps1',
    'tools\Test-PrintRxerInstalledState.ps1',
    'tools\Test-PrintRxerUninstallState.ps1',
    'tools\Test-PrintRxerReleaseManifest.ps1',
    'tools\Test-PrintRxerInstallerExtraction.ps1',
    'tools\Test-PrintRxerReleaseGate.ps1',
    'tools\Test-PrintRxerInstallPreflight.ps1',
    'tools\Test-PrintRxerFailureModes.ps1',
    'tools\Restart-PrintRxerAgent.ps1',
    'tools\Run-PrintRxerAgent.ps1',
    'tools\Run-PrintRxerAgentHidden.vbs',
    'tools\PrintRxer.ReleaseNaming.ps1',
    'tools\New-PrintRxerSupportBundle.ps1',
    'tools\New-PrintRxerRecipientGovernanceReport.ps1',
    'config\printrxer.settings.sample.json',
    'config\printrxer.settings.production.sample.json',
    'data\recipients.sample.csv',
    'bin\PrintRxer.Agent.exe',
    'bin\native\x64\PrintRxerPortMonitor.dll',
    'bin\driver-package\PrintRxer XPS Driver\PrintRxerXpsDrv.inf',
    'bin\driver-package\PrintRxer XPS Driver\printrxerxpsdrv.cat',
    'bin\driver-package\PrintRxer XPS Driver\PrintRxerDriverTest.cer',
    'bin\driver-package\PrintRxer XPS Driver\amd64\PrintRxerXpsDrv.gpd',
    'bin\driver-package\PrintRxer XPS Driver\amd64\PrintRxer-pipelineconfig.xml',
    'bin\driver-package\PrintRxer XPS Driver\amd64\PrintConfig.dll',
    'README.md',
    'INSTALL-CHECKLIST.md',
    'CHANGELOG.md',
    'DEPLOYMENT.md',
    'UNINSTALL.md',
    'DESIGN.md',
    'SAFETY-CASE.md',
    'SECURITY.md',
    'THREAT-MODEL.md',
    'docs\DECISION-LOG.md',
    'docs\HSE-PILOT-READINESS-CHECKLIST.md',
    'docs\HSE-SECURITY-CHANGE-SUMMARY.md',
    'docs\PILOT-PROPOSAL.md',
    'docs\PACKAGING-SPEC.md',
    'docs\OPERATIONS-RUNBOOK.md',
    'docs\PILOT-VALIDATION-MATRIX.md',
    'docs\RELEASE-CHECKLIST.md',
    'docs\REVIEWER-GUIDE.md',
    'docs\SECOND-MACHINE-INSTALL.md',
    'docs\SUPPORT-LOG-GUIDE.md'
)

if ($IncludeCurrentConfig -and (Test-Path -LiteralPath (Join-Path $repoRoot 'config\printrxer.settings.json'))) {
    $requiredFiles += 'config\printrxer.settings.json'
}

if ($IncludeCurrentRecipients -and (Test-Path -LiteralPath (Join-Path $repoRoot 'data\recipients.csv'))) {
    $requiredFiles += 'data\recipients.csv'
}

$signature = Get-AuthenticodeSignature -LiteralPath (Join-Path $driverPackageRoot 'printrxerxpsdrv.cat')
if ($signature.Status -ne 'Valid') {
    if (-not $AllowUnsignedDriverPackageForAudit) {
        throw 'The driver package catalog is not signed and valid. Re-run Install-PrintRxerDriver.ps1 on the build machine first.'
    }

    Write-Warning 'Creating a NON-DISTRIBUTION audit bundle with an unsigned or invalid driver catalog. Do not use this bundle for pilot install or release.'
}

Remove-Item -LiteralPath $bundleRoot -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item -LiteralPath $zipPath -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Path $bundleRoot -Force | Out-Null

$auditMissingFiles = New-Object System.Collections.Generic.List[string]
foreach ($relativePath in $requiredFiles) {
    $sourcePath = Join-Path $repoRoot $relativePath
    if (-not (Test-Path -LiteralPath $sourcePath)) {
        if ($AllowUnsignedDriverPackageForAudit -and $relativePath.StartsWith('bin\driver-package\', [System.StringComparison]::OrdinalIgnoreCase)) {
            Write-Warning "Audit bundle is missing driver-package file: $relativePath"
            $auditMissingFiles.Add($relativePath) | Out-Null
            continue
        }

        throw "Required bundle file not found: $sourcePath"
    }

    Copy-StagedFile -SourcePath $sourcePath -DestinationRoot $bundleRoot -RelativePath $relativePath
}

$instructionsPath = Join-Path $bundleRoot 'DEPLOY.txt'
$deploymentInstructions = @()
if ($AllowUnsignedDriverPackageForAudit) {
    $deploymentInstructions += @(
        'NON-DISTRIBUTION AUDIT BUNDLE',
        '',
        'This bundle was generated with -AllowUnsignedDriverPackageForAudit.',
        'It may contain an unsigned or invalid driver catalog.',
        'Do not use this bundle for pilot install, production install, or clinical deployment.',
        'Use it only to audit bundle composition, documentation inclusion, and manifest verification.',
        ''
    )
}

$deploymentInstructions += @(
    'Run from an elevated PowerShell window on the target machine:',
    'powershell -ExecutionPolicy Bypass -File .\tools\Install-PrintRxer.ps1 -UsePrebuiltArtifacts -RegisterScheduledTask',
    '',
    'Important:',
    '  - This staged bundle already contains the generated bin payloads needed for install.',
    '  - A plain GitHub source checkout does not include those generated files.',
    '  - On a machine without Visual Studio / Windows SDK / WDK tooling, use this bundle or the packaged installer rather than a source-only checkout.',
    '  - The default install is agent-only. It does not install the native port monitor, printer driver, print queue, or restart the Print Spooler.',
    '  - To install the custom Windows print stack after approval, add: -InstallMode CustomPrintStack',
    '  - To make printRxer the default printer after approval, also add: -SetAsDefault',
    '',
    'Production-oriented example with review-first defaults:',
    'powershell -ExecutionPolicy Bypass -File .\tools\Install-PrintRxer.ps1 -UsePrebuiltArtifacts -RegisterScheduledTask -ConfigTemplate Production',
    '',
    'Custom print stack example after explicit approval:',
    'powershell -ExecutionPolicy Bypass -File .\tools\Install-PrintRxer.ps1 -UsePrebuiltArtifacts -RegisterScheduledTask -InstallMode CustomPrintStack -ConfigTemplate Production',
    '',
    'If a fixed recipient override is needed for a controlled test, add it explicitly during install rather than relying on a built-in address.'
)
$deploymentInstructions | Set-Content -LiteralPath $instructionsPath -Encoding ASCII

if ($AllowUnsignedDriverPackageForAudit) {
    @(
        '# Non-distribution audit bundle',
        '',
        'This bundle was generated with `-AllowUnsignedDriverPackageForAudit`.',
        '',
        'It is intended only for repository/package audit work:',
        '',
        '- verifying bundle composition;',
        '- verifying documentation inclusion;',
        '- verifying manifest generation and hash checking;',
        '- checking accidental inclusion of live config or live recipient data.',
        '',
        'Driver package status:',
        ('- Authenticode catalog status: {0}' -f $signature.Status),
        ('- Missing driver-package files: {0}' -f $(if ($auditMissingFiles.Count -gt 0) { $auditMissingFiles -join '; ' } else { 'none detected during bundling' })),
        '',
        'It is not suitable for pilot install, production install, or clinical deployment.',
        'Generate a normal release bundle with a valid signed driver catalog before distribution.'
    ) | Set-Content -LiteralPath (Join-Path $bundleRoot 'NON-DISTRIBUTION-AUDIT-BUNDLE.md') -Encoding UTF8
}

Compress-Archive -Path (Join-Path $bundleRoot '*') -DestinationPath $zipPath -Force

& $manifestScript -OutputDirectory $OutputDirectory -ArtifactPaths @($zipPath, $instructionsPath) -ManifestPrefix $BundleName
if ($LASTEXITCODE -ne 0) {
    throw 'Bundle manifest generation failed.'
}

Write-Host "Bundle folder: $bundleRoot"
Write-Host "Bundle zip: $zipPath"
