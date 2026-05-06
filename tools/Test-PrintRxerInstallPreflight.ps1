[CmdletBinding()]
param(
    [ValidateSet('AgentOnly', 'CustomPrintStack')]
    [string]$InstallMode = 'AgentOnly',
    [string]$TaskName = 'PrintRxer Agent',
    [string]$RuntimeUser,
    [ValidateSet('Standard', 'Production')]
    [string]$ConfigTemplate = 'Production',
    [switch]$UsePrebuiltArtifacts,
    [switch]$CheckOutlookActivation,
    [string]$ReportPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$frameworkPath = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319'
$agentExePath = Join-Path $repoRoot 'bin\PrintRxer.Agent.exe'
$configDirectory = Join-Path $repoRoot 'config'
$standardConfigPath = Join-Path $configDirectory 'printrxer.settings.sample.json'
$productionConfigPath = Join-Path $configDirectory 'printrxer.settings.production.sample.json'
$configTemplatePath = if ($ConfigTemplate -eq 'Production' -and (Test-Path -LiteralPath $productionConfigPath)) { $productionConfigPath } else { $standardConfigPath }
$driverPackageRoot = Join-Path $repoRoot 'bin\driver-package\PrintRxer XPS Driver'
$monitorDllPath = Join-Path $repoRoot 'bin\native\x64\PrintRxerPortMonitor.dll'
$powershellExe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'

if ([string]::IsNullOrWhiteSpace($ReportPath)) {
    $reportDirectory = Join-Path $repoRoot 'bin\logs'
    $ReportPath = Join-Path $reportDirectory ("Test-PrintRxerInstallPreflight-report-{0}.json" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
}

function Add-Check {
    param(
        [System.Collections.Generic.List[object]]$Checks,
        [string]$Component,
        [string]$Name,
        [ValidateSet('Passed', 'Warning', 'Failed', 'Skipped')]
        [string]$Status,
        [string]$Details
    )

    $Checks.Add([pscustomobject]@{
        Component = $Component
        Name = $Name
        Status = $Status
        Details = $Details
    }) | Out-Null
}

function Resolve-ConfiguredPath {
    param(
        [string]$Path,
        [string]$BaseDirectory
    )

    $expanded = [Environment]::ExpandEnvironmentVariables($Path)
    if ([System.IO.Path]::IsPathRooted($expanded)) {
        return $expanded
    }

    return [System.IO.Path]::GetFullPath((Join-Path $BaseDirectory $expanded))
}

function Resolve-PrintRxerRuntimeUser {
    param([string]$UserName)

    $candidateNames = New-Object 'System.Collections.Generic.List[string]'
    if (-not [string]::IsNullOrWhiteSpace($UserName)) {
        $candidateNames.Add($UserName)
        if (-not $UserName.Contains('\') -and -not $UserName.Contains('@')) {
            $candidateNames.Add("$env:COMPUTERNAME\$UserName")
        }
    } else {
        $candidateNames.Add([Security.Principal.WindowsIdentity]::GetCurrent().Name)
    }

    foreach ($candidate in $candidateNames | Select-Object -Unique) {
        try {
            ([Security.Principal.NTAccount]$candidate).Translate([Security.Principal.SecurityIdentifier]) | Out-Null
            return $candidate
        } catch {
        }
    }

    return $null
}

function Test-Admin {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = [Security.Principal.WindowsPrincipal]::new($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Test-PathWritableProbe {
    param([string]$Path)

    try {
        New-Item -ItemType Directory -Path $Path -Force | Out-Null
        $probe = Join-Path $Path ('.preflight-' + [guid]::NewGuid().ToString('N') + '.tmp')
        Set-Content -LiteralPath $probe -Value 'preflight' -Encoding ASCII
        Remove-Item -LiteralPath $probe -Force
        return $true
    } catch {
        return $false
    }
}

function Get-OutlookRegistrationPath {
    $clsid = '{0006F03A-0000-0000-C000-000000000046}'
    foreach ($root in @('Registry::HKEY_CLASSES_ROOT', 'HKLM:\SOFTWARE\Classes', 'HKCU:\SOFTWARE\Classes')) {
        $key = Join-Path $root ("CLSID\$clsid\LocalServer32")
        try {
            $value = (Get-ItemProperty -LiteralPath $key -ErrorAction Stop).'(default)'
            if (-not [string]::IsNullOrWhiteSpace($value)) {
                return [string]$value
            }
        } catch {
        }
    }

    return $null
}

$checks = New-Object System.Collections.Generic.List[object]
$isAdmin = Test-Admin
$resolvedRuntimeUser = Resolve-PrintRxerRuntimeUser -UserName $RuntimeUser

Add-Check $checks 'Privileges' 'Current process elevation' ($(if ($isAdmin) { 'Passed' } else { 'Warning' })) ($(if ($isAdmin) { 'Running elevated.' } else { 'Not elevated. Install scripts can relaunch for elevation, but HSE preflight evidence is stronger when run as administrator.' }))
Add-Check $checks 'Windows' 'Operating system' 'Passed' ([Environment]::OSVersion.VersionString)
Add-Check $checks 'RuntimeUser' ($(if ($RuntimeUser) { $RuntimeUser } else { '<current user>' })) ($(if ($resolvedRuntimeUser) { 'Passed' } else { 'Failed' })) ($(if ($resolvedRuntimeUser) { "Resolved as $resolvedRuntimeUser" } else { 'Runtime user could not be resolved.' }))
Add-Check $checks 'PowerShell' $powershellExe ($(if (Test-Path -LiteralPath $powershellExe) { 'Passed' } else { 'Failed' })) 'Installer scripts use the fully qualified Windows PowerShell path.'
Add-Check $checks 'DotNetFramework' (Join-Path $frameworkPath 'csc.exe') ($(if (Test-Path -LiteralPath (Join-Path $frameworkPath 'csc.exe')) { 'Passed' } else { 'Failed' })) '.NET Framework compiler availability for local managed-agent build.'

if (-not (Test-Path -LiteralPath $configTemplatePath)) {
    Add-Check $checks 'ConfigTemplate' $configTemplatePath 'Failed' 'Selected config template is missing.'
} else {
    try {
        $config = Get-Content -LiteralPath $configTemplatePath -Raw | ConvertFrom-Json
        Add-Check $checks 'ConfigTemplate' $configTemplatePath 'Passed' 'Selected config template is parseable JSON.'
        $workingRoot = Resolve-ConfiguredPath -Path ([string]$config.Paths.WorkingRoot) -BaseDirectory $configDirectory
        $recipientSource = Resolve-ConfiguredPath -Path ([string]$config.Paths.RecipientsCsvPath) -BaseDirectory $configDirectory
        $recipientDirectory = if ([System.IO.Path]::GetExtension($recipientSource)) { Split-Path -Parent $recipientSource } else { $recipientSource }
        $rootDrive = [System.IO.Path]::GetPathRoot($workingRoot)
        $drive = Get-PSDrive -Name $rootDrive.TrimEnd('\').TrimEnd(':') -ErrorAction SilentlyContinue
        if ($drive) {
            Add-Check $checks 'DiskSpace' $rootDrive ($(if ($drive.Free -gt 512MB) { 'Passed' } else { 'Warning' })) ("Free space: {0:N0} bytes" -f $drive.Free)
        } else {
            Add-Check $checks 'DiskSpace' $rootDrive 'Warning' 'Could not determine free disk space.'
        }

        Add-Check $checks 'WorkingRoot' $workingRoot ($(if (Test-PathWritableProbe -Path $workingRoot) { 'Passed' } else { 'Warning' })) 'Preflight write probe for intended runtime data root.'
        Add-Check $checks 'RecipientSource' $recipientDirectory ($(if (Test-Path -LiteralPath $recipientDirectory) { 'Passed' } else { 'Warning' })) 'Recipient source may be seeded during install or supplied later by the pilot owner.'
    } catch {
        Add-Check $checks 'ConfigTemplate' $configTemplatePath 'Failed' $_.Exception.Message
    }
}

$requiredFiles = @(
    'tools\Install-PrintRxer.ps1',
    'tools\Install-PrintRxerAgent.ps1',
    'tools\Run-PrintRxerAgentHidden.vbs',
    'config\printrxer.settings.sample.json',
    'config\printrxer.settings.production.sample.json',
    'data\recipients.sample.csv'
)
foreach ($relativePath in $requiredFiles) {
    $path = Join-Path $repoRoot $relativePath
    Add-Check $checks 'RequiredFile' $relativePath ($(if (Test-Path -LiteralPath $path) { 'Passed' } else { 'Failed' })) 'Required for baseline agent install.'
}

if ($UsePrebuiltArtifacts) {
    Add-Check $checks 'PrebuiltAgent' $agentExePath ($(if (Test-Path -LiteralPath $agentExePath) { 'Passed' } else { 'Failed' })) 'Required when -UsePrebuiltArtifacts is used.'
} else {
    Add-Check $checks 'PrebuiltAgent' $agentExePath ($(if (Test-Path -LiteralPath $agentExePath) { 'Passed' } else { 'Warning' })) 'Existing build artifact is optional when local build tooling is available.'
}

$task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
Add-Check $checks 'ScheduledTaskConflict' $TaskName ($(if ($task) { 'Warning' } else { 'Passed' })) ($(if ($task) { 'Task already exists and install will replace/update it.' } else { 'No existing task with this name.' }))

$outlookPath = Get-OutlookRegistrationPath
Add-Check $checks 'OutlookRegistration' 'Outlook.Application CLSID' ($(if ($outlookPath) { 'Passed' } else { 'Warning' })) ($(if ($outlookPath) { $outlookPath } else { 'Outlook COM registration was not found.' }))
if ($CheckOutlookActivation) {
    if (Test-Path -LiteralPath $agentExePath) {
        try {
            $selfTestOutput = & $agentExePath self-test --config $configTemplatePath 2>&1
            $status = if ($LASTEXITCODE -eq 0) { 'Passed' } else { 'Warning' }
            Add-Check $checks 'OutlookActivation' 'Agent self-test' $status (($selfTestOutput | Select-Object -Last 3) -join ' ')
        } catch {
            Add-Check $checks 'OutlookActivation' 'Agent self-test' 'Warning' $_.Exception.Message
        }
    } else {
        Add-Check $checks 'OutlookActivation' 'Agent self-test' 'Skipped' 'Prebuilt agent is not available.'
    }
} else {
    Add-Check $checks 'OutlookActivation' 'Optional' 'Skipped' 'Use -CheckOutlookActivation for intrusive Outlook activation evidence.'
}

if ($InstallMode -eq 'CustomPrintStack') {
    $spooler = Get-Service -Name Spooler -ErrorAction SilentlyContinue
    Add-Check $checks 'PrintSpooler' 'Spooler' ($(if ($spooler) { 'Passed' } else { 'Failed' })) ($(if ($spooler) { "Status: $($spooler.Status)" } else { 'Print Spooler service was not found.' }))
    Add-Check $checks 'PortMonitorDll' $monitorDllPath ($(if (Test-Path -LiteralPath $monitorDllPath) { 'Passed' } else { 'Failed' })) 'Required for custom print stack install.'
    foreach ($relativePath in @(
        'PrintRxerXpsDrv.inf',
        'printrxerxpsdrv.cat',
        'amd64\PrintRxerXpsDrv.gpd',
        'amd64\PrintRxer-pipelineconfig.xml',
        'amd64\PrintConfig.dll'
    )) {
        $path = Join-Path $driverPackageRoot $relativePath
        Add-Check $checks 'DriverPackage' $relativePath ($(if (Test-Path -LiteralPath $path) { 'Passed' } else { 'Failed' })) 'Required for custom print stack install.'
    }

    $catPath = Join-Path $driverPackageRoot 'printrxerxpsdrv.cat'
    if (Test-Path -LiteralPath $catPath) {
        $signature = Get-AuthenticodeSignature -LiteralPath $catPath
        Add-Check $checks 'DriverSignature' $catPath ($(if ($signature.Status -eq 'Valid') { 'Passed' } else { 'Warning' })) ("Status: {0}" -f $signature.Status)
    }

    Add-Check $checks 'ExistingPrinterQueue' 'printRxer' ($(if (Get-Printer -Name 'printRxer' -ErrorAction SilentlyContinue) { 'Warning' } else { 'Passed' })) 'Existing queue will be reused or replaced by explicit custom-stack install.'
    Add-Check $checks 'ExistingPrinterPort' 'printrx:' ($(if (Get-PrinterPort -Name 'printrx:' -ErrorAction SilentlyContinue) { 'Warning' } else { 'Passed' })) 'Existing port will be reused or replaced by explicit custom-stack install.'
} else {
    Add-Check $checks 'CustomPrintStack' 'Skipped' 'Skipped' 'AgentOnly preflight does not require printer driver, port, monitor, or Print Spooler changes.'
}

$failed = @($checks | Where-Object { $_.Status -eq 'Failed' })
$warnings = @($checks | Where-Object { $_.Status -eq 'Warning' })
$parent = Split-Path -Parent $ReportPath
if (-not [string]::IsNullOrWhiteSpace($parent)) {
    New-Item -ItemType Directory -Path $parent -Force | Out-Null
}

[pscustomobject]@{
    Tool = 'Test-PrintRxerInstallPreflight'
    GeneratedAt = (Get-Date).ToString('o')
    InstallMode = $InstallMode
    ConfigTemplate = $ConfigTemplate
    RuntimeUser = $resolvedRuntimeUser
    Passed = $failed.Count -eq 0
    WarningCount = $warnings.Count
    FailedCount = $failed.Count
    Checks = @($checks.ToArray())
} | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $ReportPath -Encoding UTF8

foreach ($check in $checks) {
    $prefix = switch ($check.Status) {
        'Passed' { 'PASS' }
        'Warning' { 'WARN' }
        'Skipped' { 'SKIP' }
        default { 'FAIL' }
    }
    Write-Host ("[{0}] {1}: {2} - {3}" -f $prefix, $check.Component, $check.Name, $check.Details)
}

Write-Host "Report: $ReportPath"
if ($failed.Count -gt 0) {
    exit 1
}
