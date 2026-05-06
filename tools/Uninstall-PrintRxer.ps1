[CmdletBinding()]
param(
    [string]$TaskName = 'PrintRxer Agent',
    [string]$ConfigPath,
    [switch]$RemoveData,
    [switch]$KeepLogs,
    [switch]$KeepRecipients,
    [switch]$RemoveRecipients,
    [switch]$PlanOnly,
    [string]$ReportPath,
    [string]$OptionsPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$powershellExe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
$pnputilExe = Join-Path $env:WINDIR 'System32\pnputil.exe'
$logDirectory = Join-Path $repoRoot 'bin\logs'
$logPath = Join-Path $logDirectory 'Uninstall-PrintRxer.log'
if ([string]::IsNullOrWhiteSpace($ReportPath)) {
    $ReportPath = Join-Path $logDirectory ("Uninstall-PrintRxer-report-{0}.json" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
}
$script:UninstallReport = New-Object System.Collections.Generic.List[object]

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

    $script:TaskName = [string]$options.TaskName
    $script:ConfigPath = [string]$options.ConfigPath
    $script:RemoveData = [bool]$options.RemoveData
    $script:KeepLogs = [bool]$options.KeepLogs
    $script:KeepRecipients = [bool]$options.KeepRecipients
    $script:RemoveRecipients = [bool]$options.RemoveRecipients
    $script:PlanOnly = [bool]$options.PlanOnly
    $script:ReportPath = [string]$options.ReportPath
}

function New-RelaunchOptionsFile {
    param(
        [hashtable]$Options
    )

    $path = New-TemporaryFile
    [pscustomobject]$Options | Export-Clixml -LiteralPath $path
    return $path
}

function Write-Step {
    param(
        [string]$Message
    )

    Write-Host "[PrintRxer.Uninstall] $Message"
}

function Add-ReportItem {
    param(
        [string]$Component,
        [string]$Name,
        [string]$Status,
        [string]$Details
    )

    $script:UninstallReport.Add([pscustomobject]@{
        Component = $Component
        Name = $Name
        Status = $Status
        Details = $Details
        Timestamp = (Get-Date).ToString('o')
    }) | Out-Null
}

function Save-UninstallReport {
    param(
        [string]$Path,
        [string]$Mode,
        [string]$PriorSpoolerStatus,
        [string]$FinalSpoolerStatus
    )

    $parent = Split-Path -Parent $Path
    if (-not [string]::IsNullOrWhiteSpace($parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }

    $items = @($script:UninstallReport.ToArray())
    [pscustomobject]@{
        Tool = 'Uninstall-PrintRxer'
        Mode = $Mode
        GeneratedAt = (Get-Date).ToString('o')
        PriorSpoolerStatus = $PriorSpoolerStatus
        FinalSpoolerStatus = $FinalSpoolerStatus
        Items = $items
    } | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $Path -Encoding UTF8
}

function Stop-PrintRxerAgentProcesses {
    $processes = Get-Process -Name 'PrintRxer.Agent' -ErrorAction SilentlyContinue
    if ($processes) {
        if ($PlanOnly) {
            Add-ReportItem 'AgentProcess' 'PrintRxer.Agent' 'WouldRemove' ("Running process IDs: " + (($processes | Select-Object -ExpandProperty Id) -join ', '))
            return
        }

        $processes | Stop-Process -Force
        Write-Step 'Stopped running PrintRxer.Agent processes.'
        Add-ReportItem 'AgentProcess' 'PrintRxer.Agent' 'Removed' ("Stopped process IDs: " + (($processes | Select-Object -ExpandProperty Id) -join ', '))
    } else {
        Add-ReportItem 'AgentProcess' 'PrintRxer.Agent' 'NotPresent' 'No running agent process was found.'
    }
}

function Remove-PrintRxerQueue {
    param(
        [string]$PrinterName
    )

    $printer = Get-Printer -Name $PrinterName -ErrorAction SilentlyContinue
    if (-not $printer) {
        Add-ReportItem 'PrinterQueue' $PrinterName 'NotPresent' 'Printer queue was not present.'
        return
    }

    if ($PlanOnly) {
        Add-ReportItem 'PrinterQueue' $PrinterName 'WouldRemove' 'Printer queue is present.'
        return
    }

    $jobs = Get-PrintJob -PrinterName $PrinterName -ErrorAction SilentlyContinue
    foreach ($job in $jobs) {
        try {
            Remove-PrintJob -PrinterName $PrinterName -ID $job.ID -ErrorAction Stop
        } catch {
            Write-Warning "Unable to remove queued print job $($job.ID) from '$PrinterName': $($_.Exception.Message)"
        }
    }

    Remove-Printer -Name $PrinterName -ErrorAction Stop
    Write-Step "Removed printer queue $PrinterName"
    Add-ReportItem 'PrinterQueue' $PrinterName 'Removed' 'Printer queue was removed.'
}

function Remove-PrintRxerPort {
    param(
        [string]$PortName
    )

    $port = Get-PrinterPort -Name $PortName -ErrorAction SilentlyContinue
    if (-not $port) {
        Add-ReportItem 'PrinterPort' $PortName 'NotPresent' 'Printer port was not present.'
        return
    }

    if ($PlanOnly) {
        Add-ReportItem 'PrinterPort' $PortName 'WouldRemove' 'Printer port is present.'
        return
    }

    try {
        Remove-PrinterPort -Name $PortName -ErrorAction Stop
        Write-Step "Removed printer port $PortName"
        Add-ReportItem 'PrinterPort' $PortName 'Removed' 'Printer port was removed.'
    } catch {
        $boundPrinters = Get-CimInstance Win32_Printer -ErrorAction SilentlyContinue | Where-Object { $_.PortName -eq $PortName }
        if ($boundPrinters) {
            Add-ReportItem 'PrinterPort' $PortName 'Failed' $_.Exception.Message
            throw
        }

        Write-Warning "Printer port '$PortName' could not be removed immediately, but no printers are still bound to it. Continuing so the monitor removal can complete cleanup."
        Add-ReportItem 'PrinterPort' $PortName 'Warning' 'Port could not be removed immediately, but no printers are bound to it.'
    }
}

function Remove-PrintRxerDriver {
    param(
        [string]$DriverName
    )

    $driver = Get-PrinterDriver -Name $DriverName -ErrorAction SilentlyContinue
    if (-not $driver) {
        Add-ReportItem 'PrinterDriver' $DriverName 'NotPresent' 'Printer driver was not present.'
        return
    }

    if ($PlanOnly) {
        Add-ReportItem 'PrinterDriver' $DriverName 'WouldRemove' 'Printer driver is present.'
        return
    }

    try {
        Remove-PrinterDriver -Name $DriverName -ErrorAction Stop
    } catch {
        Write-Warning "Remove-PrinterDriver failed for '$DriverName': $($_.Exception.Message). Trying quiet driver-store cleanup."
        Remove-PrintRxerDriverPackagesFromStore
    }

    if (Get-PrinterDriver -Name $DriverName -ErrorAction SilentlyContinue) {
        Write-Warning "Printer driver '$DriverName' is still present after uninstall attempts."
        Add-ReportItem 'PrinterDriver' $DriverName 'Warning' 'Printer driver is still present after uninstall attempts.'
    } else {
        Write-Step "Removed printer driver $DriverName"
        Add-ReportItem 'PrinterDriver' $DriverName 'Removed' 'Printer driver was removed.'
    }
}

function Get-PrintRxerPublishedDriverInfs {
    if (-not (Test-Path -LiteralPath $pnputilExe)) {
        return @()
    }

    $output = & $pnputilExe /enum-drivers 2>$null
    $publishedName = $null
    $matchesPrintRxer = $false
    $matchesOriginalInf = $false
    $publishedNames = New-Object System.Collections.Generic.List[string]

    foreach ($line in @($output)) {
        if ($line -match '^\s*Published Name:\s*(.+?)\s*$') {
            if ($publishedName -and $matchesPrintRxer -and $matchesOriginalInf) {
                $publishedNames.Add($publishedName) | Out-Null
            }

            $publishedName = $Matches[1]
            $matchesPrintRxer = $false
            $matchesOriginalInf = $false
            continue
        }

        if ($line -match '^\s*Original Name:\s*printrxerxpsdrv\.inf\s*$') {
            $matchesOriginalInf = $true
            continue
        }

        if ($line -match '^\s*Provider Name:\s*PrintRxer\s*$') {
            $matchesPrintRxer = $true
        }
    }

    if ($publishedName -and $matchesPrintRxer -and $matchesOriginalInf) {
        $publishedNames.Add($publishedName) | Out-Null
    }

    return @($publishedNames.ToArray())
}

function Remove-PrintRxerDriverPackagesFromStore {
    $publishedInfs = @(Get-PrintRxerPublishedDriverInfs)
    if ($publishedInfs.Count -eq 0) {
        Add-ReportItem 'DriverStore' 'PrintRxer' 'NotPresent' 'No PrintRxer driver-store package was found by pnputil.'
        return
    }

    foreach ($publishedInf in $publishedInfs) {
        $arguments = @('/delete-driver', $publishedInf, '/uninstall', '/force')
        $result = & $pnputilExe @arguments 2>&1
        $exitCode = $LASTEXITCODE
        if ($exitCode -eq 0) {
            Add-ReportItem 'DriverStore' $publishedInf 'Removed' (($result | Out-String).Trim())
        } else {
            Write-Warning "pnputil could not remove PrintRxer driver package '$publishedInf' (exit code $exitCode)."
            Add-ReportItem 'DriverStore' $publishedInf 'Warning' (($result | Out-String).Trim())
        }
    }
}

function Remove-PrintRxerMonitor {
    param(
        [string]$MonitorName,
        [string]$SystemDllPath,
        [string]$MonitorRegistryPath
    )

    if (-not ('PrintRxerDeleteMonitorNative' -as [type])) {
        Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;

public static class PrintRxerDeleteMonitorNative
{
    [DllImport("winspool.drv", SetLastError = true, CharSet = CharSet.Unicode, EntryPoint = "DeleteMonitorW")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static extern bool DeleteMonitor(string pName, string pEnvironment, string pMonitorName);
}
"@
    }

    $spooler = Get-Service -Name Spooler
    $spoolerWasRunning = $spooler.Status -eq 'Running'

    if ($PlanOnly) {
        $monitorPresent = Test-Path -LiteralPath $MonitorRegistryPath
        $dllPresent = Test-Path -LiteralPath $SystemDllPath
        $status = if ($monitorPresent -or $dllPresent) { 'WouldRemove' } else { 'NotPresent' }
        Add-ReportItem 'PortMonitor' $MonitorName $status ("RegistryPresent={0}; DllPresent={1}; SpoolerStatus={2}" -f $monitorPresent, $dllPresent, $spooler.Status)
        return
    }

    if ($spoolerWasRunning) {
        Stop-Service -Name Spooler -Force
    }

    try {
        if (Test-Path -LiteralPath $MonitorRegistryPath) {
            $deleted = [PrintRxerDeleteMonitorNative]::DeleteMonitor($null, $null, $MonitorName)
            if (-not $deleted) {
                $lastError = [Runtime.InteropServices.Marshal]::GetLastWin32Error()
                Write-Warning "DeleteMonitor failed for '$MonitorName' with Win32 error $lastError. Removing registry key as fallback."
            }
        }

        if (Test-Path -LiteralPath $MonitorRegistryPath) {
            Remove-Item -LiteralPath $MonitorRegistryPath -Recurse -Force -ErrorAction SilentlyContinue
        }

        if (Test-Path -LiteralPath $SystemDllPath) {
            Remove-Item -LiteralPath $SystemDllPath -Force
        }
    } finally {
        if ($spoolerWasRunning) {
            Start-Service -Name Spooler
        } else {
            $currentSpooler = Get-Service -Name Spooler
            if ($currentSpooler.Status -eq 'Running') {
                Stop-Service -Name Spooler -Force
            }
        }
    }

    Write-Step "Removed monitor $MonitorName"
    Add-ReportItem 'PortMonitor' $MonitorName 'Removed' 'Port monitor registry key and DLL were removed where present.'
}

function Remove-PrintRxerData {
    param(
        [string]$WorkingRoot,
        [string]$RecipientDirectory,
        [bool]$KeepLogs,
        [bool]$RemoveRecipients
    )

    if (-not (Test-Path -LiteralPath $WorkingRoot)) {
        Add-ReportItem 'WorkingRoot' $WorkingRoot 'NotPresent' 'Working root was not present.'
        return
    }

    $pathsToRemove = @(
        (Join-Path $WorkingRoot 'spool'),
        (Join-Path $WorkingRoot 'incoming'),
        (Join-Path $WorkingRoot 'processing'),
        (Join-Path $WorkingRoot 'archive')
    )

    if (-not $KeepLogs) {
        $pathsToRemove += (Join-Path $WorkingRoot 'logs')
    }

    if ($RemoveRecipients -and $RecipientDirectory -and (Test-Path -LiteralPath $RecipientDirectory)) {
        $pathsToRemove += $RecipientDirectory
    } elseif ($RecipientDirectory) {
        Add-ReportItem 'RecipientSource' $RecipientDirectory 'Preserved' 'Recipient data retained by default. Use -RemoveRecipients with -RemoveData to remove it.'
    }

    foreach ($path in $pathsToRemove | Select-Object -Unique) {
        if (Test-Path -LiteralPath $path) {
            if ($PlanOnly) {
                Add-ReportItem 'DataPath' $path 'WouldRemove' 'Data path exists and would be removed.'
                continue
            }

            Remove-Item -LiteralPath $path -Recurse -Force -ErrorAction SilentlyContinue
            Write-Step "Removed data path $path"
            Add-ReportItem 'DataPath' $path 'Removed' 'Data path was removed.'
        } else {
            Add-ReportItem 'DataPath' $path 'NotPresent' 'Data path was not present.'
        }
    }

    $remaining = Get-ChildItem -LiteralPath $WorkingRoot -Force -ErrorAction SilentlyContinue
    if (-not $remaining) {
        if ($PlanOnly) {
            Add-ReportItem 'WorkingRoot' $WorkingRoot 'WouldRemove' 'Working root would be removed if empty.'
        } else {
            Remove-Item -LiteralPath $WorkingRoot -Recurse -Force -ErrorAction SilentlyContinue
            Write-Step "Removed working root $WorkingRoot"
            Add-ReportItem 'WorkingRoot' $WorkingRoot 'Removed' 'Working root was empty and removed.'
        }
    } else {
        Add-ReportItem 'WorkingRoot' $WorkingRoot 'Preserved' 'Working root still contains retained data.'
    }
}

Import-RelaunchOptions -Path $OptionsPath

if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path $repoRoot 'config\printrxer.settings.json'
}

if (-not $PlanOnly -and -not ([Security.Principal.WindowsPrincipal] [Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    $relaunchOptionsPath = New-RelaunchOptionsFile @{
        TaskName = $TaskName
        ConfigPath = $ConfigPath
        RemoveData = [bool]$RemoveData
        KeepLogs = [bool]$KeepLogs
        KeepRecipients = [bool]$KeepRecipients
        RemoveRecipients = [bool]$RemoveRecipients
        PlanOnly = [bool]$PlanOnly
        ReportPath = $ReportPath
    }

    $elevatedProcess = Start-Process -FilePath $powershellExe -Verb RunAs -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath, '-OptionsPath', $relaunchOptionsPath) -PassThru -Wait
    if ($null -eq $elevatedProcess) {
        throw 'Failed to launch elevated uninstall process.'
    }

    if ($elevatedProcess.ExitCode -ne 0) {
        throw "Elevated uninstall process failed with exit code $($elevatedProcess.ExitCode)."
    }

    Write-Host 'Elevated uninstall completed successfully.'
    exit 0
}

New-Item -ItemType Directory -Path $logDirectory -Force | Out-Null
$transcriptStarted = $false
try {
    Start-Transcript -Path $logPath -Force | Out-Null
    $transcriptStarted = $true
} catch {
    Write-Warning "Transcript logging could not be started: $($_.Exception.Message)"
    Add-ReportItem 'Transcript' $logPath 'Warning' $_.Exception.Message
}

try {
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

    $systemDllPath = Join-Path $env:WINDIR 'System32\PrintRxerPortMonitor.dll'
    $monitorRegistryPath = "HKLM:\SYSTEM\CurrentControlSet\Control\Print\Monitors\$monitorName"

    $priorSpoolerStatus = (Get-Service -Name Spooler -ErrorAction SilentlyContinue).Status.ToString()

    Write-Step 'Stopping running agent processes.'
    Stop-PrintRxerAgentProcesses

    $task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    if ($task) {
        if ($PlanOnly) {
            Add-ReportItem 'ScheduledTask' $TaskName 'WouldRemove' 'Scheduled task is present.'
        } else {
            try {
                Stop-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
            } catch {
            }

            Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
            Write-Step "Removed scheduled task $TaskName"
            Add-ReportItem 'ScheduledTask' $TaskName 'Removed' 'Scheduled task was unregistered.'
        }
    } else {
        Add-ReportItem 'ScheduledTask' $TaskName 'NotPresent' 'Scheduled task was not present.'
    }

    Remove-PrintRxerQueue -PrinterName $printerName
    Remove-PrintRxerPort -PortName $portName
    Remove-PrintRxerDriver -DriverName $driverName
    Remove-PrintRxerMonitor -MonitorName $monitorName -SystemDllPath $systemDllPath -MonitorRegistryPath $monitorRegistryPath

    if ($RemoveData) {
        if ($KeepRecipients) {
            Write-Warning '-KeepRecipients is retained for compatibility but recipients are now preserved by default. Use -RemoveRecipients to remove recipient data.'
        }

        Remove-PrintRxerData -WorkingRoot $workingRoot -RecipientDirectory $recipientDirectory -KeepLogs:$KeepLogs -RemoveRecipients:$RemoveRecipients
    } else {
        Write-Step 'Leaving working data in place. Use -RemoveData to remove ProgramData contents.'
        Add-ReportItem 'WorkingRoot' $workingRoot 'Preserved' 'Working data retained because -RemoveData was not used.'
        Add-ReportItem 'RecipientSource' $recipientDirectory 'Preserved' 'Recipient data retained by default.'
    }

    $finalSpoolerStatus = (Get-Service -Name Spooler -ErrorAction SilentlyContinue).Status.ToString()
    $uninstallMode = if ($PlanOnly) { 'PlanOnly' } else { 'Execute' }
    Save-UninstallReport -Path $ReportPath -Mode $uninstallMode -PriorSpoolerStatus $priorSpoolerStatus -FinalSpoolerStatus $finalSpoolerStatus

    if ($PlanOnly) {
        Write-Step 'PrintRxer uninstall plan completed. No changes were made.'
    } else {
        Write-Step 'PrintRxer uninstall completed.'
    }
    Write-Host "Log: $logPath"
    Write-Host "Report: $ReportPath"
} finally {
    if ($transcriptStarted) {
        Stop-Transcript | Out-Null
    }
}
