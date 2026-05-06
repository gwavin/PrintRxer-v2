[CmdletBinding()]
param(
    [string]$Path,
    [string]$CertificateSubject = 'CN=printRxer',
    [string]$CertificateFriendlyName = 'printRxer Code Signing Certificate',
    [string]$OptionsPath,
    [string]$ExportCertificatePath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$powershellExe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'

function Import-RelaunchOptions {
    param(
        [string]$Path
    )

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return
    }

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "Relaunch options file not found: $Path"
    }

    try {
        $options = Import-Clixml -LiteralPath $Path
    } finally {
        Remove-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue
    }

    if ($null -eq $options) {
        return
    }

    $script:Path = [string]$options.Path
    $script:CertificateSubject = [string]$options.CertificateSubject
    $script:CertificateFriendlyName = [string]$options.CertificateFriendlyName
    $script:ExportCertificatePath = [string]$options.ExportCertificatePath
}

function New-RelaunchOptionsFile {
    param(
        [hashtable]$Options
    )

    $path = New-TemporaryFile
    [pscustomobject]$Options | Export-Clixml -LiteralPath $path
    return $path
}

Import-RelaunchOptions -Path $OptionsPath
$isAdmin = ([Security.Principal.WindowsPrincipal] [Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
$certutilExe = Join-Path $env:WINDIR 'System32\certutil.exe'

if ([string]::IsNullOrWhiteSpace($Path)) {
    throw 'A target file path is required. Provide -Path directly, or launch the script with -OptionsPath so it can import the relaunch parameters.'
}

$resolvedPath = (Resolve-Path -LiteralPath $Path).ProviderPath
if (-not (Test-Path -LiteralPath $resolvedPath)) {
    throw "File to sign was not found: $Path"
}

if ([string]::IsNullOrWhiteSpace($ExportCertificatePath)) {
    $ExportCertificatePath = [System.IO.Path]::ChangeExtension($resolvedPath, '.cer')
}

$exportDirectory = Split-Path -Parent $ExportCertificatePath
if (-not [string]::IsNullOrWhiteSpace($exportDirectory)) {
    New-Item -ItemType Directory -Path $exportDirectory -Force | Out-Null
}

$signtool = Get-ChildItem 'C:\Program Files (x86)\Windows Kits\10\bin\*\x64\signtool.exe' -File |
    Sort-Object FullName -Descending |
    Select-Object -First 1 -ExpandProperty FullName

if (-not $signtool) {
    throw 'Could not locate signtool.exe in the Windows Kits bin directory.'
}

$certificateStoreLocation = if ($isAdmin) { 'Cert:\LocalMachine\My' } else { 'Cert:\CurrentUser\My' }
$certificate = New-SelfSignedCertificate `
    -Type CodeSigningCert `
    -Subject $CertificateSubject `
    -FriendlyName $CertificateFriendlyName `
    -CertStoreLocation $certificateStoreLocation `
    -KeyExportPolicy Exportable `
    -KeyAlgorithm RSA `
    -KeyLength 2048 `
    -HashAlgorithm SHA256 `
    -NotAfter (Get-Date).AddYears(5)

Export-Certificate -Cert $certificate -FilePath $ExportCertificatePath -Force | Out-Null
if ($isAdmin) {
    Import-Certificate -FilePath $ExportCertificatePath -CertStoreLocation 'Cert:\LocalMachine\Root' | Out-Null
    Import-Certificate -FilePath $ExportCertificatePath -CertStoreLocation 'Cert:\LocalMachine\TrustedPublisher' | Out-Null
}
else {
    & $certutilExe -user -addstore Root $ExportCertificatePath | Out-Null
    if ($LASTEXITCODE -ne 0) {
        throw 'certutil failed while trusting the signing certificate in CurrentUser\\Root.'
    }

    & $certutilExe -user -addstore TrustedPublisher $ExportCertificatePath | Out-Null
    if ($LASTEXITCODE -ne 0) {
        throw 'certutil failed while trusting the signing certificate in CurrentUser\\TrustedPublisher.'
    }
}

$signArguments = @('sign', '/v', '/fd', 'SHA256', '/sha1', $certificate.Thumbprint, '/s', 'My')
if ($isAdmin) {
    $signArguments += '/sm'
}
$signArguments += $resolvedPath

& $signtool $signArguments
if ($LASTEXITCODE -ne 0) {
    throw 'signtool failed while signing the target binary.'
}

$signature = Get-AuthenticodeSignature -LiteralPath $resolvedPath
if ($signature.Status -ne 'Valid') {
    throw "The signed binary did not validate successfully. Status: $($signature.Status)"
}

Write-Host "Signed binary: $resolvedPath"
Write-Host "Signing certificate: $CertificateSubject"
Write-Host "Exported certificate: $ExportCertificatePath"
Write-Host ("Certificate store scope: {0}" -f $(if ($isAdmin) { 'LocalMachine' } else { 'CurrentUser' }))
