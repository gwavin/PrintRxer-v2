[CmdletBinding()]
param(
    [ValidateSet('AgentOnly', 'CustomPrintStack')]
    [string]$InstallMode = 'CustomPrintStack',
    [string]$TaskName = 'PrintRxer Agent',
    [string]$ConfigPath,
    [string]$ReportPath,
    [switch]$SkipAgentProcessCheck
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path $repoRoot 'config\printrxer.settings.json'
}

if ([string]::IsNullOrWhiteSpace($ReportPath)) {
    $reportDirectory = Join-Path $repoRoot 'bin\logs'
    $ReportPath = Join-Path $reportDirectory ("Test-PrintRxerInstalledState-report-{0}.json" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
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

function Test-ProtectedAcl {
    param(
        [string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        return $false
    }

    $acl = Get-Acl -LiteralPath $Path
    return $acl.AreAccessRulesProtected
}

function Test-ReparsePoint {
    param([string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        return $false
    }

    return [bool]((Get-Item -LiteralPath $Path -Force).Attributes -band [System.IO.FileAttributes]::ReparsePoint)
}

function Test-BroadWriteAcl {
    param([string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        return $false
    }

    $dangerousRights = @(
        [System.Security.AccessControl.FileSystemRights]::FullControl,
        [System.Security.AccessControl.FileSystemRights]::Modify,
        [System.Security.AccessControl.FileSystemRights]::Write,
        [System.Security.AccessControl.FileSystemRights]::WriteData,
        [System.Security.AccessControl.FileSystemRights]::CreateDirectories,
        [System.Security.AccessControl.FileSystemRights]::CreateFiles,
        [System.Security.AccessControl.FileSystemRights]::AppendData,
        [System.Security.AccessControl.FileSystemRights]::Delete,
        [System.Security.AccessControl.FileSystemRights]::DeleteSubdirectoriesAndFiles,
        [System.Security.AccessControl.FileSystemRights]::ChangePermissions,
        [System.Security.AccessControl.FileSystemRights]::TakeOwnership
    )
    $broadSids = @('S-1-1-0', 'S-1-5-11', 'S-1-5-32-545')
    $acl = Get-Acl -LiteralPath $Path
    foreach ($rule in $acl.Access) {
        if ($rule.AccessControlType -ne 'Allow') {
            continue
        }

        try {
            $sid = ([System.Security.Principal.NTAccount]$rule.IdentityReference).Translate([System.Security.Principal.SecurityIdentifier]).Value
        } catch {
            $sid = $rule.IdentityReference.Value
        }

        if ($broadSids -contains $sid) {
            foreach ($dangerousRight in $dangerousRights) {
                if (($rule.FileSystemRights -band $dangerousRight) -eq $dangerousRight) {
                    return $true
                }
            }
        }
    }

    return $false
}

$checks = New-Object System.Collections.Generic.List[object]
$printerName = 'printRxer'
$driverName = 'PrintRxer XPS Driver'
$portName = 'printrx:'
$monitorName = 'PrintRxer Port Monitor'
$agentExePath = Join-Path $repoRoot 'bin\PrintRxer.Agent.exe'
$workingRoot = Join-Path $env:ProgramData 'printRxer'
$recipientDirectory = Join-Path $workingRoot 'data\recipients'
$requireJobOwnerMatch = $false

Add-Check $checks 'Config' $ConfigPath (Test-Path -LiteralPath $ConfigPath) 'Configuration file should exist.'
Add-Check $checks 'AgentExecutable' $agentExePath (Test-Path -LiteralPath $agentExePath) 'Managed agent executable should exist.'
Add-Check $checks 'ApplicationRoot' $repoRoot (Test-Path -LiteralPath $repoRoot) 'Application root should exist.'
Add-Check $checks 'ApplicationRootReparsePoint' $repoRoot (-not (Test-ReparsePoint -Path $repoRoot)) 'Application root should not be a reparse point.'

if (Test-Path -LiteralPath $ConfigPath) {
    $config = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
    $configDirectory = Split-Path -Parent $ConfigPath
    if ($config.Printer) {
        if ($config.Printer.Name) { $printerName = [string]$config.Printer.Name }
        if ($config.Printer.DriverName) { $driverName = [string]$config.Printer.DriverName }
        if ($config.Printer.PortName) { $portName = [string]$config.Printer.PortName }
    }
    if ($config.Paths -and $config.Paths.WorkingRoot) {
        $workingRoot = Resolve-ConfiguredPath -Path ([string]$config.Paths.WorkingRoot) -BaseDirectory $configDirectory
    }
    if ($config.Paths -and $config.Paths.RecipientsCsvPath) {
        $recipientSource = Resolve-ConfiguredPath -Path ([string]$config.Paths.RecipientsCsvPath) -BaseDirectory $configDirectory
        $recipientDirectory = if ([System.IO.Path]::GetExtension($recipientSource)) { Split-Path -Parent $recipientSource } else { $recipientSource }
    }
    if ($config.Processing -and $null -ne $config.Processing.RequireJobOwnerMatch) {
        $requireJobOwnerMatch = [bool]$config.Processing.RequireJobOwnerMatch
    }
}

$task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
Add-Check $checks 'ScheduledTask' $TaskName ($null -ne $task) 'Scheduled task should exist.'
if ($task) {
    $taskAction = @($task.Actions | Select-Object -First 1)[0]
    $usesHiddenLauncher = $taskAction.Execute -match 'wscript\.exe$' -and $taskAction.Arguments -match 'Run-PrintRxerAgentHidden\.vbs'
    Add-Check $checks 'ScheduledTaskAction' $TaskName $usesHiddenLauncher 'Scheduled task should use the hidden VBS launcher to avoid console flash.'
    Add-Check $checks 'ScheduledTaskWorkingDirectory' $TaskName ([string]::Equals($taskAction.WorkingDirectory, $repoRoot, [System.StringComparison]::OrdinalIgnoreCase)) 'Scheduled task working directory should be the repository/install root.'
}

if (-not $SkipAgentProcessCheck) {
    $agentProcesses = @(Get-Process -Name 'PrintRxer.Agent' -ErrorAction SilentlyContinue)
    Add-Check $checks 'AgentProcess' 'PrintRxer.Agent' ($agentProcesses.Count -gt 0) ('Running process count: {0}' -f $agentProcesses.Count)
}

Add-Check $checks 'WorkingRoot' $workingRoot (Test-Path -LiteralPath $workingRoot) 'Working root should exist.'
Add-Check $checks 'RecipientSource' $recipientDirectory (Test-Path -LiteralPath $recipientDirectory) 'Recipient directory should exist.'
Add-Check $checks 'WorkingRootReparsePoint' $workingRoot (-not (Test-ReparsePoint -Path $workingRoot)) 'Runtime working root should not be a reparse point.'

if ($repoRoot.StartsWith($env:ProgramData, [System.StringComparison]::OrdinalIgnoreCase)) {
    Add-Check $checks 'ApplicationRootAcl' $repoRoot (Test-ProtectedAcl -Path $repoRoot) 'ProgramData-hosted application root ACL inheritance should be disabled by installer hardening.'
    Add-Check $checks 'ApplicationRootBroadWriteAcl' $repoRoot (-not (Test-BroadWriteAcl -Path $repoRoot)) 'Application root should not grant write access to broad local groups.'
}
if ($workingRoot.StartsWith($env:ProgramData, [System.StringComparison]::OrdinalIgnoreCase)) {
    Add-Check $checks 'WorkingRootAcl' $workingRoot (Test-ProtectedAcl -Path $workingRoot) 'Working root ACL inheritance should be disabled by installer hardening.'
    $workingRootHasBroadWrite = Test-BroadWriteAcl -Path $workingRoot
    Add-Check $checks 'WorkingRootBroadWriteAcl' $workingRoot (($requireJobOwnerMatch -and $workingRootHasBroadWrite) -or (-not $workingRootHasBroadWrite)) 'Runtime working root should grant broad write only for per-user owner-matched shared-workstation installs.'
}
if ($recipientDirectory -and $recipientDirectory.StartsWith($env:ProgramData, [System.StringComparison]::OrdinalIgnoreCase)) {
    Add-Check $checks 'RecipientSourceAcl' $recipientDirectory (Test-ProtectedAcl -Path $recipientDirectory) 'Recipient directory ACL inheritance should be disabled by installer hardening.'
}

if ([string]::Equals($InstallMode, 'CustomPrintStack', [System.StringComparison]::OrdinalIgnoreCase)) {
    $monitorRegistryPath = "HKLM:\SYSTEM\CurrentControlSet\Control\Print\Monitors\$monitorName"
    $systemDllPath = Join-Path $env:WINDIR 'System32\PrintRxerPortMonitor.dll'

    Add-Check $checks 'PrinterQueue' $printerName ($null -ne (Get-Printer -Name $printerName -ErrorAction SilentlyContinue)) 'Printer queue should exist.'
    Add-Check $checks 'PrinterPort' $portName ($null -ne (Get-PrinterPort -Name $portName -ErrorAction SilentlyContinue)) 'Printer port should exist.'
    Add-Check $checks 'PrinterDriver' $driverName ($null -ne (Get-PrinterDriver -Name $driverName -ErrorAction SilentlyContinue)) 'Printer driver should exist.'
    Add-Check $checks 'PortMonitorRegistry' $monitorRegistryPath (Test-Path -LiteralPath $monitorRegistryPath) 'Port monitor registry key should exist.'
    Add-Check $checks 'PortMonitorDll' $systemDllPath (Test-Path -LiteralPath $systemDllPath) 'Port monitor DLL should exist.'
}

$failed = @($checks | Where-Object { $_.Status -eq 'Failed' })
$parent = Split-Path -Parent $ReportPath
if (-not [string]::IsNullOrWhiteSpace($parent)) {
    New-Item -ItemType Directory -Path $parent -Force | Out-Null
}

[pscustomobject]@{
    Tool = 'Test-PrintRxerInstalledState'
    GeneratedAt = (Get-Date).ToString('o')
    InstallMode = $InstallMode
    ConfigPath = $ConfigPath
    Passed = $failed.Count -eq 0
    Checks = @($checks.ToArray())
} | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $ReportPath -Encoding UTF8

foreach ($check in $checks) {
    $prefix = if ($check.Status -eq 'Passed') { 'PASS' } else { 'FAIL' }
    Write-Host ("[{0}] {1}: {2}" -f $prefix, $check.Component, $check.Name)
}

Write-Host "Report: $ReportPath"

if ($failed.Count -gt 0) {
    exit 1
}
