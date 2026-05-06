[CmdletBinding()]
param(
    [string]$TaskName = 'PrintRxer Agent',
    [string]$ConfigPath,
    [switch]$ExpectDataRemoved,
    [switch]$ExpectRecipientsRemoved,
    [string]$ReportPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path $repoRoot 'config\printrxer.settings.json'
}

if ([string]::IsNullOrWhiteSpace($ReportPath)) {
    $reportDirectory = Join-Path $repoRoot 'bin\logs'
    $ReportPath = Join-Path $reportDirectory ("Test-PrintRxerUninstallState-report-{0}.json" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
}

function Add-Check {
    param(
        [System.Collections.ArrayList]$Checks,
        [string]$Component,
        [string]$Name,
        [object]$Passed,
        [string]$Details
    )

    $check = [pscustomobject]@{
        Component = $Component
        Name = $Name
        Status = if ([bool]$Passed) { 'Passed' } else { 'Failed' }
        Details = $Details
    }
    $Checks.Add([object]$check) | Out-Null
}

$printerName = 'printRxer'
$driverName = 'PrintRxer XPS Driver'
$portName = 'printrx:'
$monitorName = 'PrintRxer Port Monitor'
$workingRoot = Join-Path $env:ProgramData 'printRxer'
$recipientDirectory = Join-Path $workingRoot 'data\recipients'

if (Test-Path -LiteralPath $ConfigPath) {
    $config = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
    $configDirectory = Split-Path -Parent $ConfigPath
    if ($config.Printer) {
        if ($config.Printer.Name) { $printerName = [string]$config.Printer.Name }
        if ($config.Printer.DriverName) { $driverName = [string]$config.Printer.DriverName }
        if ($config.Printer.PortName) { $portName = [string]$config.Printer.PortName }
    }
    if ($config.Paths -and $config.Paths.WorkingRoot) {
        $workingRoot = [Environment]::ExpandEnvironmentVariables([string]$config.Paths.WorkingRoot)
        if (-not [System.IO.Path]::IsPathRooted($workingRoot)) {
            $workingRoot = [System.IO.Path]::GetFullPath((Join-Path $configDirectory $workingRoot))
        }
    }
    if ($config.Paths -and $config.Paths.RecipientsCsvPath) {
        $recipientSource = [Environment]::ExpandEnvironmentVariables([string]$config.Paths.RecipientsCsvPath)
        if (-not [System.IO.Path]::IsPathRooted($recipientSource)) {
            $recipientSource = [System.IO.Path]::GetFullPath((Join-Path $configDirectory $recipientSource))
        }
        $recipientDirectory = if ([System.IO.Path]::GetExtension($recipientSource)) { Split-Path -Parent $recipientSource } else { $recipientSource }
    }
}

$checks = New-Object System.Collections.ArrayList
$systemDllPath = Join-Path $env:WINDIR 'System32\PrintRxerPortMonitor.dll'
$monitorRegistryPath = "HKLM:\SYSTEM\CurrentControlSet\Control\Print\Monitors\$monitorName"

Add-Check $checks 'ScheduledTask' $TaskName (-not (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue)) 'Scheduled task should be absent after uninstall.'
Add-Check $checks 'AgentProcess' 'PrintRxer.Agent' (-not (Get-Process -Name 'PrintRxer.Agent' -ErrorAction SilentlyContinue)) 'No PrintRxer.Agent process should be running after uninstall.'
Add-Check $checks 'PrinterQueue' $printerName (-not (Get-Printer -Name $printerName -ErrorAction SilentlyContinue)) 'Printer queue should be absent after uninstall.'
Add-Check $checks 'PrinterPort' $portName (-not (Get-PrinterPort -Name $portName -ErrorAction SilentlyContinue)) 'Printer port should be absent after uninstall.'
Add-Check $checks 'PrinterDriver' $driverName (-not (Get-PrinterDriver -Name $driverName -ErrorAction SilentlyContinue)) 'Printer driver should be absent after uninstall.'
Add-Check $checks 'PortMonitorRegistry' $monitorRegistryPath (-not (Test-Path -LiteralPath $monitorRegistryPath)) 'Port monitor registry key should be absent after uninstall.'
Add-Check $checks 'PortMonitorDll' $systemDllPath (-not (Test-Path -LiteralPath $systemDllPath)) 'Port monitor DLL should be absent after uninstall.'

if ($ExpectDataRemoved) {
    Add-Check $checks 'WorkingRoot' $workingRoot (-not (Test-Path -LiteralPath $workingRoot)) 'Working root was expected to be removed.'
} else {
    Add-Check $checks 'WorkingRoot' $workingRoot $true 'Working root may be retained by default.'
}

if ($ExpectRecipientsRemoved) {
    Add-Check $checks 'RecipientSource' $recipientDirectory (-not (Test-Path -LiteralPath $recipientDirectory)) 'Recipient source was expected to be removed.'
} else {
    Add-Check $checks 'RecipientSource' $recipientDirectory $true 'Recipient source may be retained by default.'
}

$failed = @($checks | Where-Object { $_.Status -eq 'Failed' })
$parent = Split-Path -Parent $ReportPath
if (-not [string]::IsNullOrWhiteSpace($parent)) {
    New-Item -ItemType Directory -Path $parent -Force | Out-Null
}

[pscustomobject]@{
    Tool = 'Test-PrintRxerUninstallState'
    GeneratedAt = (Get-Date).ToString('o')
    ConfigPath = $ConfigPath
    Passed = $failed.Count -eq 0
    Checks = @($checks)
} | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $ReportPath -Encoding UTF8

foreach ($check in $checks) {
    $prefix = if ($check.Status -eq 'Passed') { 'PASS' } else { 'FAIL' }
    Write-Host ("[{0}] {1}: {2}" -f $prefix, $check.Component, $check.Name)
}

Write-Host "Report: $ReportPath"

if ($failed.Count -gt 0) {
    exit 1
}
