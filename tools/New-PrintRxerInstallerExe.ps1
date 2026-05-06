[CmdletBinding()]
param(
    [string]$OutputDirectory,
    [string]$InstallerName,
    [string]$BundleName,
    [switch]$IncludeCurrentConfig = $true,
    [switch]$IncludeCurrentRecipients = $true,
    [switch]$SkipBundleBuild = $true,
    [switch]$SignInstaller,
    [switch]$AllowUnsignedDriverPackageForAudit,
    [string]$CertificateSubject = 'CN=printRxer'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$frameworkPath = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319'
$compilerPath = Join-Path $frameworkPath 'csc.exe'
$powershellExe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
$sourcePath = Join-Path $repoRoot 'installer\PrintRxer.Installer.cs'
$bundleScript = Join-Path $PSScriptRoot 'New-PrintRxerDeploymentBundle.ps1'
$releaseNamingScript = Join-Path $PSScriptRoot 'PrintRxer.ReleaseNaming.ps1'
$brandingIconScript = Join-Path $PSScriptRoot 'New-PrintRxerBrandingIcon.ps1'
$signingScript = Join-Path $PSScriptRoot 'Sign-PrintRxerBinary.ps1'
$manifestScript = Join-Path $PSScriptRoot 'New-PrintRxerReleaseManifest.ps1'
. $releaseNamingScript

if (-not (Test-Path -LiteralPath $compilerPath)) {
    throw "C# compiler not found at $compilerPath"
}

if ([string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory = Join-Path $repoRoot 'bin\deployment'
}

$stamp = New-PrintRxerReleaseStamp
if ([string]::IsNullOrWhiteSpace($InstallerName)) {
    $InstallerName = Get-PrintRxerInstallerName -Stamp $stamp
    if ($AllowUnsignedDriverPackageForAudit -and $InstallerName -notmatch 'non-distribution|audit') {
        $InstallerName += '-NON-DISTRIBUTION-AUDIT'
    }
} elseif ($AllowUnsignedDriverPackageForAudit -and $InstallerName -notmatch 'non-distribution|audit') {
    throw "-AllowUnsignedDriverPackageForAudit requires an InstallerName containing 'non-distribution' or 'audit'."
}
if ([string]::IsNullOrWhiteSpace($BundleName)) {
    $BundleName = Get-PrintRxerInstallerBundleName -InstallerName $InstallerName
    if ($AllowUnsignedDriverPackageForAudit -and $BundleName -notmatch 'non-distribution|audit') {
        $BundleName += '-NON-DISTRIBUTION-AUDIT'
    }
}

$bundleParameters = @{
    OutputDirectory = $OutputDirectory
    BundleName = $BundleName
    IncludeCurrentConfig = [bool]$IncludeCurrentConfig
    IncludeCurrentRecipients = [bool]$IncludeCurrentRecipients
}
if ($SkipBundleBuild) {
    $bundleParameters.SkipBuild = $true
}
if ($AllowUnsignedDriverPackageForAudit) {
    $bundleParameters.AllowUnsignedDriverPackageForAudit = $true
}

& $bundleScript @bundleParameters

$bundleZipPath = Join-Path $OutputDirectory ($BundleName + '.zip')
if (-not (Test-Path -LiteralPath $bundleZipPath)) {
    throw "Expected bundle zip not found: $bundleZipPath"
}

New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
$outputPath = Join-Path $OutputDirectory ($InstallerName + '.exe')
$readmePath = Join-Path $OutputDirectory ($InstallerName + '-INSTALL-ME-FIRST.txt')
$iconPath = Join-Path $repoRoot 'bin\branding\printRxer-installer.ico'

& $powershellExe -ExecutionPolicy Bypass -File $brandingIconScript -OutputPath $iconPath
if ($LASTEXITCODE -ne 0) {
    throw 'Brand icon generation failed.'
}
if (-not (Test-Path -LiteralPath $iconPath)) {
    throw "Expected brand icon not found: $iconPath"
}

$references = @(
    (Join-Path $frameworkPath 'Microsoft.CSharp.dll'),
    (Join-Path $frameworkPath 'System.dll'),
    (Join-Path $frameworkPath 'System.Core.dll'),
    (Join-Path $frameworkPath 'System.IO.Compression.dll'),
    (Join-Path $frameworkPath 'System.IO.Compression.FileSystem.dll'),
    (Join-Path $frameworkPath 'System.Windows.Forms.dll')
)
$referenceArguments = $references | ForEach-Object { '/reference:"{0}"' -f $_ }

& $compilerPath `
    /nologo `
    /target:winexe `
    /platform:x64 `
    ('/out:{0}' -f $outputPath) `
    ('/win32icon:{0}' -f $iconPath) `
    ('/resource:{0},PrintRxer.Bundle.zip' -f $bundleZipPath) `
    $referenceArguments `
    $sourcePath

if ($LASTEXITCODE -ne 0) {
    throw "Installer compilation failed with exit code $LASTEXITCODE"
}

if ($SignInstaller) {
    $certificatePath = [System.IO.Path]::ChangeExtension($outputPath, '.cer')
    & $powershellExe -ExecutionPolicy Bypass -File $signingScript -Path $outputPath -CertificateSubject $CertificateSubject -ExportCertificatePath $certificatePath
    if ($LASTEXITCODE -ne 0) {
        throw 'Installer signing failed.'
    }

    Write-Host "Signing certificate export: $certificatePath"
}

$readmeLines = @(
    'printRxer pilot install',
    '',
    'Files:',
    '  - ' + [System.IO.Path]::GetFileName($outputPath),
    '',
    'What the tester needs:',
    '  1. Local administrator rights on the target PC.',
    '  2. Microsoft Outlook installed and already signed in.',
    '  3. A short maintenance window. The default install is agent-only; the custom print stack is opt-in.',
    '',
    'Install steps:',
    '  1. Right-click the installer exe and choose Run as administrator, or double-click and approve UAC.',
    '  2. Wait for setup to finish.',
    '  3. Confirm that the PrintRxer Agent scheduled task exists.',
    '  4. Do not expect a printRxer printer unless the custom print stack was explicitly selected.',
    '',
    'Custom print stack option after approval:',
    '  - Use --custom-print-stack on the installer, or use the extracted install script with -InstallMode CustomPrintStack.',
    '  - Add --set-default-printer or -SetAsDefault only when the pilot machine has explicitly approved a default-printer change.',
    '',
    'Safer production-style script option:',
    '  - Use the extracted install script with -ConfigTemplate Production for review-first defaults and retention enabled; this remains agent-only unless -InstallMode CustomPrintStack is supplied.',
    '',
    'Important notes:',
    '  - This is still an experimental build.',
    '  - The install requires admin rights, but day-to-day use should not.',
    '  - Mail sending depends on the local Outlook profile on that PC.',
    '  - Recipient updates live under C:\ProgramData\printRxer\data\recipients',
    '  - Release-manifest and SHA256 files are generated beside the installer output.',
    '  - Run docs\RELEASE-CHECKLIST.md before handing this build to a pilot user.',
    '',
    'If Windows warns about the publisher:',
    $(if ($SignInstaller) {
        '  - The installer was signed by this packaging script.'
        '  - On a machine that does not yet trust the local printRxer test certificate, Windows may still show a trust warning.'
        '  - That is expected for this experimental certificate.'
    } else {
        '  - This installer was not signed because -SignInstaller was not supplied.'
        '  - Build pilot candidates with -SignInstaller unless there is a documented reason not to.'
    })
)
if ($AllowUnsignedDriverPackageForAudit) {
    $readmeLines = @(
        'NON-DISTRIBUTION AUDIT INSTALLER',
        '',
        'This installer was generated with -AllowUnsignedDriverPackageForAudit.',
        'It may embed a bundle with an unsigned or incomplete driver package.',
        'Do not use this installer for pilot install, production install, or clinical deployment.',
        'Use it only to verify installer extraction, bundle composition, and manifest evidence.',
        ''
    ) + $readmeLines
}
$readmeLines | Set-Content -LiteralPath $readmePath -Encoding ASCII

$artifactPaths = @($outputPath, $bundleZipPath, $readmePath)
if ($SignInstaller -and (Test-Path -LiteralPath $certificatePath)) {
    $artifactPaths += $certificatePath
}

& $manifestScript -OutputDirectory $OutputDirectory -ArtifactPaths $artifactPaths -ManifestPrefix $InstallerName
if ($LASTEXITCODE -ne 0) {
    throw 'Release manifest generation failed.'
}

Write-Host "Installer exe: $outputPath"
Write-Host "Embedded bundle: $bundleZipPath"
Write-Host "Installer icon: $iconPath"
Write-Host "Installer note: $readmePath"
