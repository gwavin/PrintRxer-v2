[CmdletBinding()]
param(
    [string]$PrinterName = 'printRxer',
    [string]$AgentTaskName = 'PrintRxer Agent',
    [string]$ConfigPath,
    [int]$SequentialCount = 10,
    [int]$BurstCount = 5,
    [switch]$IncludeRecoveryInterrupt
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path $repoRoot 'config\printrxer.settings.json'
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

$workingRoot = Join-Path (Join-Path $env:ProgramData 'printRxer') 'work'
if (Test-Path -LiteralPath $ConfigPath) {
    $config = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
    if ($config.Paths -and $config.Paths.WorkingRoot) {
        $workingRoot = Resolve-ConfiguredPath -Path ([string]$config.Paths.WorkingRoot) -BaseDirectory (Split-Path -Parent $ConfigPath)
    }
}

function Get-AgentProcess {
    Get-Process -Name 'PrintRxer.Agent' -ErrorAction SilentlyContinue | Select-Object -First 1
}

function Get-QueueSnapshot {
    [pscustomobject]@{
        PrintJobs = @(Get-PrintJob -PrinterName $PrinterName -ErrorAction SilentlyContinue).Count
        Incoming = @(Get-ChildItem (Join-Path $workingRoot 'incoming') -Directory -ErrorAction SilentlyContinue).Count
        Processing = @(Get-ChildItem (Join-Path $workingRoot 'processing') -Directory -ErrorAction SilentlyContinue).Count
    }
}

function Assert-QueueIdle {
    $agent = Get-AgentProcess
    $snapshot = Get-QueueSnapshot
    $pickerOpen = $agent -and $agent.MainWindowTitle -eq 'Choose Recipient'
    if ($pickerOpen -or $snapshot.PrintJobs -ne 0 -or $snapshot.Incoming -ne 0 -or $snapshot.Processing -ne 0) {
        throw "Live picker stress test requires an idle system. PrintJobs=$($snapshot.PrintJobs), Incoming=$($snapshot.Incoming), Processing=$($snapshot.Processing), PickerOpen=$pickerOpen."
    }
}

function Wait-ForPicker {
    param([int]$TimeoutSeconds = 25)

    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        $agent = Get-AgentProcess
        if ($agent -and $agent.MainWindowTitle -eq 'Choose Recipient' -and $agent.Responding) {
            return $agent
        }

        Start-Sleep -Milliseconds 250
    }

    return $null
}

function Wait-ForNoPicker {
    param([int]$TimeoutSeconds = 15)

    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        $agent = Get-AgentProcess
        if (-not $agent -or $agent.MainWindowTitle -ne 'Choose Recipient') {
            return $true
        }

        Start-Sleep -Milliseconds 250
    }

    return $false
}

function Wait-ForQueueIdle {
    param([int]$TimeoutSeconds = 45)

    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        $agent = Get-AgentProcess
        $snapshot = Get-QueueSnapshot
        $pickerOpen = $agent -and $agent.MainWindowTitle -eq 'Choose Recipient'
        if (-not $pickerOpen -and $snapshot.PrintJobs -eq 0 -and $snapshot.Incoming -eq 0 -and $snapshot.Processing -eq 0) {
            return $true
        }

        Start-Sleep -Milliseconds 500
    }

    return $false
}

function Send-HarmlessPrintJob {
    param([string]$Label)

    @(
        $Label,
        'Harmless printRxer live picker stress test.',
        'No recipient is selected; the picker is closed without sending.'
    ) | Out-Printer -Name $PrinterName
}

function Close-NextPicker {
    param([string]$Label)

    $picker = Wait-ForPicker
    if (-not $picker) {
        throw "Picker did not appear for $Label."
    }

    if (-not $picker.CloseMainWindow()) {
        throw "Could not close picker for $Label."
    }

    if (-not (Wait-ForNoPicker)) {
        throw "Picker did not close after $Label."
    }
}

function Get-AgentCrashEvents {
    param([datetime]$StartTime)

    @(Get-WinEvent -FilterHashtable @{LogName='Application'; StartTime=$StartTime} -ErrorAction SilentlyContinue |
        Where-Object {
            $_.ProviderName -match 'Application Error|\.NET Runtime|Windows Error Reporting' -and
            $_.Message -match 'PrintRxer.Agent'
        })
}

Assert-QueueIdle
$startedAt = Get-Date
$closedPickers = 0

for ($i = 1; $i -le $SequentialCount; $i++) {
    $label = 'Sequential live picker stress {0:00}' -f $i
    Send-HarmlessPrintJob -Label $label
    Close-NextPicker -Label $label
    $closedPickers++
    if (-not (Wait-ForQueueIdle)) {
        throw "Queue did not return to idle after $label."
    }
}

for ($i = 1; $i -le $BurstCount; $i++) {
    Send-HarmlessPrintJob -Label ('Burst live picker stress {0:00}' -f $i)
}

for ($i = 1; $i -le $BurstCount; $i++) {
    Close-NextPicker -Label ('burst picker {0:00}' -f $i)
    $closedPickers++
}

if (-not (Wait-ForQueueIdle -TimeoutSeconds 90)) {
    throw 'Queue did not return to idle after burst live picker stress.'
}

if ($IncludeRecoveryInterrupt) {
    Send-HarmlessPrintJob -Label 'Recovery interruption live picker stress'
    $picker = Wait-ForPicker
    if (-not $picker) {
        throw 'Picker did not appear before recovery interruption.'
    }

    Stop-ScheduledTask -TaskName $AgentTaskName -ErrorAction SilentlyContinue
    Get-Process -Id $picker.Id -ErrorAction SilentlyContinue | Stop-Process -Force
    Start-Sleep -Seconds 2
    Start-ScheduledTask -TaskName $AgentTaskName

    Close-NextPicker -Label 'recovered interruption picker'
    $closedPickers++

    if (-not (Wait-ForQueueIdle -TimeoutSeconds 90)) {
        throw 'Queue did not return to idle after recovery interruption stress.'
    }
}

$events = @(Get-AgentCrashEvents -StartTime $startedAt)
if ($events.Count -gt 0) {
    throw "PrintRxer.Agent crash events were recorded during live picker stress: $($events.Count)."
}

$agent = Get-AgentProcess
$snapshot = Get-QueueSnapshot
[pscustomobject]@{
    StartedAt = $startedAt
    CompletedAt = Get-Date
    SequentialCount = $SequentialCount
    BurstCount = $BurstCount
    IncludeRecoveryInterrupt = [bool]$IncludeRecoveryInterrupt
    PickersClosedWithoutSending = $closedPickers
    AgentPid = if ($agent) { $agent.Id } else { $null }
    AgentResponding = if ($agent) { $agent.Responding } else { $false }
    WorkingSetMB = if ($agent) { [math]::Round($agent.WorkingSet64 / 1MB, 1) } else { $null }
    PrivateMB = if ($agent) { [math]::Round($agent.PrivateMemorySize64 / 1MB, 1) } else { $null }
    CrashEvents = $events.Count
    PrintJobs = $snapshot.PrintJobs
    Incoming = $snapshot.Incoming
    Processing = $snapshot.Processing
}
