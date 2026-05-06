[CmdletBinding()]
param(
    [switch]$UsePrebuiltArtifacts,
    [switch]$RegisterScheduledTask = $true,
    [ValidateSet('AgentOnly', 'CustomPrintStack')]
    [string]$InstallMode = 'AgentOnly',
    [switch]$SetAsDefault,
    [string]$TaskName = 'PrintRxer Agent',
    [string]$RuntimeUser,
    [switch]$PerUserInteractiveAgent,
    [ValidateSet('Standard', 'Production')]
    [string]$ConfigTemplate = 'Standard',
    [string]$OptionsPath,
    [string]$RecipientOverride,
    [ValidateSet('SaveDraft', 'Display')]
    [string]$SendMode,
    [string]$SendUsingAccountSmtp,
    [string]$ReportPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$powershellExe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
$repoRoot = Split-Path -Parent $PSScriptRoot
$logDirectory = Join-Path $repoRoot 'bin\logs'
$logPath = Join-Path $logDirectory 'Install-PrintRxer.log'
$bootstrapLogPath = Join-Path $logDirectory 'Install-PrintRxer.bootstrap.log'
if ([string]::IsNullOrWhiteSpace($ReportPath)) {
    $ReportPath = Join-Path $logDirectory ("Install-PrintRxer-report-{0}.json" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
}
$script:InstallReport = New-Object System.Collections.Generic.List[object]

function Write-JsonUtf8NoBom {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [object]$Value
    )

    $json = $Value | ConvertTo-Json -Depth 6
    $encoding = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Path, $json + [Environment]::NewLine, $encoding)
}

function Resolve-PrintRxerRuntimeUser {
    param(
        [string]$UserName
    )

    if (-not [string]::IsNullOrWhiteSpace($UserName)) {
        return $UserName
    }

    return [Security.Principal.WindowsIdentity]::GetCurrent().Name
}

function Write-BootstrapTrace {
    param(
        [string]$Message
    )

    try {
        New-Item -ItemType Directory -Path $logDirectory -Force | Out-Null
        Add-Content -LiteralPath $bootstrapLogPath -Value ((Get-Date -Format 's') + ' ' + $Message)
    }
    catch {
    }
}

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

    $script:UsePrebuiltArtifacts = [bool]$options.UsePrebuiltArtifacts
    $script:RegisterScheduledTask = [bool]$options.RegisterScheduledTask
    if (-not [string]::IsNullOrWhiteSpace([string]$options.InstallMode)) {
        $script:InstallMode = [string]$options.InstallMode
    }
    $script:SetAsDefault = [bool]$options.SetAsDefault
    $script:TaskName = [string]$options.TaskName
    $script:RuntimeUser = [string]$options.RuntimeUser
    $script:PerUserInteractiveAgent = [bool]$options.PerUserInteractiveAgent
    if (-not [string]::IsNullOrWhiteSpace([string]$options.ConfigTemplate)) {
        $script:ConfigTemplate = [string]$options.ConfigTemplate
    }
    if (-not [string]::IsNullOrWhiteSpace([string]$options.RecipientOverride)) {
        $script:RecipientOverride = [string]$options.RecipientOverride
    }
    if (-not [string]::IsNullOrWhiteSpace([string]$options.SendMode)) {
        $script:SendMode = [string]$options.SendMode
    }
    if (-not [string]::IsNullOrWhiteSpace([string]$options.SendUsingAccountSmtp)) {
        $script:SendUsingAccountSmtp = [string]$options.SendUsingAccountSmtp
    }
    if (-not [string]::IsNullOrWhiteSpace([string]$options.ReportPath)) {
        $script:ReportPath = [string]$options.ReportPath
    }
}

function New-RelaunchOptionsFile {
    param(
        [hashtable]$Options
    )

    New-Item -ItemType Directory -Path $logDirectory -Force | Out-Null
    $path = Join-Path $logDirectory ('Install-PrintRxer.options.' + [guid]::NewGuid().ToString('N') + '.clixml')
    [pscustomobject]$Options | Export-Clixml -LiteralPath $path
    return $path
}

function Add-ReportItem {
    param(
        [string]$Component,
        [string]$Name,
        [string]$Status,
        [string]$Details
    )

    $script:InstallReport.Add([pscustomobject]@{
        Component = $Component
        Name = $Name
        Status = $Status
        Details = $Details
        Timestamp = (Get-Date).ToString('o')
    }) | Out-Null
}

function Save-InstallReport {
    param(
        [string]$Path,
        [string]$InstallMode,
        [string]$TaskName,
        [string]$RuntimeUser,
        [string]$ConfigPath,
        [string]$AgentExePath
    )

    $parent = Split-Path -Parent $Path
    if (-not [string]::IsNullOrWhiteSpace($parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }

    [pscustomobject]@{
        Tool = 'Install-PrintRxer'
        Mode = $InstallMode
        GeneratedAt = (Get-Date).ToString('o')
        TaskName = $TaskName
        RuntimeUser = $RuntimeUser
        ConfigPath = $ConfigPath
        AgentExePath = $AgentExePath
        Items = @($script:InstallReport.ToArray())
    } | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $Path -Encoding UTF8
}

Write-BootstrapTrace 'Script start.'
try {
    Import-RelaunchOptions -Path $OptionsPath
} catch {
    Write-BootstrapTrace ("Import-RelaunchOptions failed: " + $_.Exception.Message)
    throw
}
$resolvedRuntimeUser = Resolve-PrintRxerRuntimeUser -UserName $RuntimeUser
Write-BootstrapTrace ("Resolved runtime user: " + $resolvedRuntimeUser)

if (-not ([Security.Principal.WindowsPrincipal] [Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-BootstrapTrace 'Entering non-admin relaunch branch.'
    $relaunchOptionsPath = New-RelaunchOptionsFile @{
        UsePrebuiltArtifacts = [bool]$UsePrebuiltArtifacts
        RegisterScheduledTask = [bool]$RegisterScheduledTask
        InstallMode = $InstallMode
        SetAsDefault = [bool]$SetAsDefault
        TaskName = $TaskName
        RuntimeUser = $resolvedRuntimeUser
        PerUserInteractiveAgent = [bool]$PerUserInteractiveAgent
        ConfigTemplate = $ConfigTemplate
        RecipientOverride = $RecipientOverride
        SendMode = $SendMode
        SendUsingAccountSmtp = $SendUsingAccountSmtp
        ReportPath = $ReportPath
    }

    try {
        $elevatedProcess = Start-Process -FilePath $powershellExe -Verb RunAs -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath, '-OptionsPath', $relaunchOptionsPath) -PassThru -Wait
    } catch {
        Add-ReportItem 'Elevation' 'Install-PrintRxer' 'Failed' $_.Exception.Message
        Save-InstallReport -Path $ReportPath -InstallMode $InstallMode -TaskName $TaskName -RuntimeUser $resolvedRuntimeUser -ConfigPath (Join-Path $repoRoot 'config\printrxer.settings.json') -AgentExePath (Join-Path $repoRoot 'bin\PrintRxer.Agent.exe')
        Write-Host "Report: $ReportPath"
        throw
    }
    if ($null -eq $elevatedProcess) {
        Add-ReportItem 'Elevation' 'Install-PrintRxer' 'Failed' 'Failed to launch elevated install process.'
        Save-InstallReport -Path $ReportPath -InstallMode $InstallMode -TaskName $TaskName -RuntimeUser $resolvedRuntimeUser -ConfigPath (Join-Path $repoRoot 'config\printrxer.settings.json') -AgentExePath (Join-Path $repoRoot 'bin\PrintRxer.Agent.exe')
        Write-Host "Report: $ReportPath"
        throw 'Failed to launch elevated install process.'
    }
    Write-BootstrapTrace ("Elevated child exit code: " + $elevatedProcess.ExitCode)
    if ($elevatedProcess.ExitCode -ne 0) {
        Add-ReportItem 'Elevation' 'Install-PrintRxer' 'Failed' "Elevated install process failed with exit code $($elevatedProcess.ExitCode)."
        Save-InstallReport -Path $ReportPath -InstallMode $InstallMode -TaskName $TaskName -RuntimeUser $resolvedRuntimeUser -ConfigPath (Join-Path $repoRoot 'config\printrxer.settings.json') -AgentExePath (Join-Path $repoRoot 'bin\PrintRxer.Agent.exe')
        Write-Host "Report: $ReportPath"
        throw "Elevated install process failed with exit code $($elevatedProcess.ExitCode)."
    }

    Write-Host 'Elevated install completed successfully.'
    exit 0
}

# This bootstrapper orchestrates local install scripts and local artifacts; it
# does not fetch runtime payloads from a remote service.
$agentInstallScript = Join-Path $PSScriptRoot 'Install-PrintRxerAgent.ps1'
$portInstallScript = Join-Path $PSScriptRoot 'Install-PrintRxerPortMonitor.ps1'
$driverInstallScript = Join-Path $PSScriptRoot 'Install-PrintRxerDriver.ps1'
$configPath = Join-Path $repoRoot 'config\printrxer.settings.json'
$agentExePath = Join-Path $repoRoot 'bin\PrintRxer.Agent.exe'

function Write-Step {
    param([string]$Message)
    Write-Host "[PrintRxer.Setup] $Message"
}

function Add-InstalledStateReport {
    param(
        [string]$InstallMode,
        [string]$TaskName,
        [string]$ConfigPath,
        [string]$AgentExePath
    )

    Add-ReportItem 'Config' $ConfigPath ($(if (Test-Path -LiteralPath $ConfigPath) { 'Present' } else { 'Missing' })) 'Configuration path after install.'
    Add-ReportItem 'AgentExecutable' $AgentExePath ($(if (Test-Path -LiteralPath $AgentExePath) { 'Present' } else { 'Missing' })) 'Managed agent executable after install.'

    $task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    Add-ReportItem 'ScheduledTask' $TaskName ($(if ($task) { 'Present' } else { 'Missing' })) 'Scheduled task state after install.'

    $agentProcesses = @(Get-Process -Name 'PrintRxer.Agent' -ErrorAction SilentlyContinue)
    $processDetails = if ($agentProcesses.Count -gt 0) { 'Running process IDs: ' + (($agentProcesses | Select-Object -ExpandProperty Id) -join ', ') } else { 'No running agent process was found.' }
    Add-ReportItem 'AgentProcess' 'PrintRxer.Agent' ($(if ($agentProcesses.Count -gt 0) { 'Present' } else { 'Missing' })) $processDetails

    if (Test-Path -LiteralPath $ConfigPath) {
        $installedConfig = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
        $workingRoot = [Environment]::ExpandEnvironmentVariables([string]$installedConfig.Paths.WorkingRoot)
        $recipientSource = [Environment]::ExpandEnvironmentVariables([string]$installedConfig.Paths.RecipientsCsvPath)
        if (-not [System.IO.Path]::IsPathRooted($workingRoot)) {
            $workingRoot = [System.IO.Path]::GetFullPath((Join-Path (Split-Path -Parent $ConfigPath) $workingRoot))
        }
        if (-not [System.IO.Path]::IsPathRooted($recipientSource)) {
            $recipientSource = [System.IO.Path]::GetFullPath((Join-Path (Split-Path -Parent $ConfigPath) $recipientSource))
        }
        $recipientDirectory = if ([System.IO.Path]::GetExtension($recipientSource)) { Split-Path -Parent $recipientSource } else { $recipientSource }
        Add-ReportItem 'WorkingRoot' $workingRoot ($(if (Test-Path -LiteralPath $workingRoot) { 'Present' } else { 'Missing' })) 'Working root after install.'
        Add-ReportItem 'RecipientSource' $recipientDirectory ($(if (Test-Path -LiteralPath $recipientDirectory) { 'Present' } else { 'Missing' })) 'Recipient directory after install.'
    }

    if ([string]::Equals($InstallMode, 'CustomPrintStack', [System.StringComparison]::OrdinalIgnoreCase)) {
        $printerName = 'printRxer'
        $driverName = 'PrintRxer XPS Driver'
        $portName = 'printrx:'
        if (Test-Path -LiteralPath $ConfigPath) {
            $installedConfig = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
            if ($installedConfig.Printer) {
                if ($installedConfig.Printer.Name) { $printerName = [string]$installedConfig.Printer.Name }
                if ($installedConfig.Printer.DriverName) { $driverName = [string]$installedConfig.Printer.DriverName }
                if ($installedConfig.Printer.PortName) { $portName = [string]$installedConfig.Printer.PortName }
            }
        }

        Add-ReportItem 'PrinterQueue' $printerName ($(if (Get-Printer -Name $printerName -ErrorAction SilentlyContinue) { 'Present' } else { 'Missing' })) 'Printer queue after install.'
        Add-ReportItem 'PrinterPort' $portName ($(if (Get-PrinterPort -Name $portName -ErrorAction SilentlyContinue) { 'Present' } else { 'Missing' })) 'Printer port after install.'
        Add-ReportItem 'PrinterDriver' $driverName ($(if (Get-PrinterDriver -Name $driverName -ErrorAction SilentlyContinue) { 'Present' } else { 'Missing' })) 'Printer driver after install.'
        Add-ReportItem 'PortMonitor' 'PrintRxer Port Monitor' ($(if (Test-Path -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Control\Print\Monitors\PrintRxer Port Monitor') { 'Present' } else { 'Missing' })) 'Port monitor registry state after install.'
    }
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
    Write-Step "Install mode: $InstallMode"
    Add-ReportItem 'InstallRequest' 'InstallMode' 'Requested' $InstallMode
    Add-ReportItem 'InstallRequest' 'RuntimeUser' 'Requested' $resolvedRuntimeUser
    Add-ReportItem 'InstallRequest' 'PerUserInteractiveAgent' 'Requested' ([bool]$PerUserInteractiveAgent).ToString()
    if ($SetAsDefault -and -not [string]::Equals($InstallMode, 'CustomPrintStack', [System.StringComparison]::OrdinalIgnoreCase)) {
        throw '-SetAsDefault requires -InstallMode CustomPrintStack because agent-only install does not create or modify a printer queue.'
    }

    Write-Step 'Installing managed agent files and configuration.'
    Add-ReportItem 'InstallStep' 'ManagedAgent' 'Started' 'Installing managed agent files, config, working directories, and optional scheduled task.'
    $agentArguments = @(
        '-NoProfile',
        '-ExecutionPolicy', 'Bypass',
        '-File', $agentInstallScript,
        '-TaskName', $TaskName,
        '-RuntimeUser', $resolvedRuntimeUser,
        '-ConfigTemplate', $ConfigTemplate
    )
    if ($PerUserInteractiveAgent) {
        $agentArguments += '-PerUserInteractiveAgent'
    }
    if ($RegisterScheduledTask) {
        $agentArguments += '-RegisterScheduledTask'
    }
    if ($UsePrebuiltArtifacts) {
        $agentArguments += '-SkipBuild'
    }

    & $powershellExe $agentArguments
    if ($LASTEXITCODE -ne 0) {
        Add-ReportItem 'InstallStep' 'ManagedAgent' 'Failed' 'Managed agent installation returned a non-zero exit code.'
        throw 'Managed agent installation failed.'
    }
    Add-ReportItem 'InstallStep' 'ManagedAgent' 'Completed' 'Managed agent installation completed.'

    if (-not (Test-Path -LiteralPath $configPath)) {
        throw "Configuration file not found after agent install: $configPath"
    }

    $config = Get-Content -LiteralPath $configPath -Raw | ConvertFrom-Json
    if ($PSBoundParameters.ContainsKey('RecipientOverride')) {
        $config.Mail.RecipientOverride = $RecipientOverride
    }
    if ($PSBoundParameters.ContainsKey('SendMode')) {
        $config.Mail.SendMode = $SendMode
    }
    if ($PSBoundParameters.ContainsKey('SendUsingAccountSmtp')) {
        $config.Mail.SendUsingAccountSmtp = $SendUsingAccountSmtp
    }
    if ($PerUserInteractiveAgent) {
        $config.Processing | Add-Member -MemberType NoteProperty -Name RequireJobOwnerMatch -Value $true -Force
    }

    Write-JsonUtf8NoBom -Path $configPath -Value $config
    Write-Step "Updated configuration at $configPath"
    Add-ReportItem 'Config' $configPath 'Updated' 'Configuration was written after applying installer overrides.'

    if ([string]::Equals($InstallMode, 'CustomPrintStack', [System.StringComparison]::OrdinalIgnoreCase)) {
        Write-Step 'Installing native port monitor.'
        Add-ReportItem 'InstallStep' 'PortMonitor' 'Started' 'Installing native port monitor.'
        $portArguments = @(
            '-NoProfile',
            '-ExecutionPolicy', 'Bypass',
            '-File', $portInstallScript,
            '-RuntimeUser', $(if ($PerUserInteractiveAgent) { 'BUILTIN\Users' } else { $resolvedRuntimeUser })
        )
        if ($UsePrebuiltArtifacts) {
            $portArguments += '-SkipBuild'
        }

        & $powershellExe $portArguments
        if ($LASTEXITCODE -ne 0) {
            Add-ReportItem 'InstallStep' 'PortMonitor' 'Failed' 'Native port monitor installation returned a non-zero exit code.'
            throw 'Native port monitor installation failed.'
        }
        Add-ReportItem 'InstallStep' 'PortMonitor' 'Completed' 'Native port monitor installation completed.'

        Write-Step 'Installing printer driver and queue.'
        Add-ReportItem 'InstallStep' 'PrinterDriverAndQueue' 'Started' 'Installing printer driver and queue.'
        $driverArguments = @(
            '-NoProfile',
            '-ExecutionPolicy', 'Bypass',
            '-File', $driverInstallScript
        )
        if ($SetAsDefault) {
            $driverArguments += '-SetAsDefault'
        }
        if ($UsePrebuiltArtifacts) {
            $driverArguments += '-UsePrebuiltPackage'
        }

        & $powershellExe $driverArguments
        if ($LASTEXITCODE -ne 0) {
            Add-ReportItem 'InstallStep' 'PrinterDriverAndQueue' 'Failed' 'Printer driver or queue installation returned a non-zero exit code.'
            throw 'Printer driver or queue installation failed.'
        }
        Add-ReportItem 'InstallStep' 'PrinterDriverAndQueue' 'Completed' 'Printer driver and queue installation completed.'
    } else {
        Write-Step 'Skipping native port monitor, printer driver, print queue, and Print Spooler changes because install mode is AgentOnly.'
        Add-ReportItem 'InstallStep' 'CustomPrintStack' 'Skipped' 'InstallMode was AgentOnly.'
    }

    Write-Step 'Restarting the agent so the latest config is active.'
    Get-Process -Name 'PrintRxer.Agent' -ErrorAction SilentlyContinue | Stop-Process -Force
    Start-Sleep -Seconds 1

    if ($RegisterScheduledTask) {
        Start-ScheduledTask -TaskName $TaskName
        Add-ReportItem 'AgentStart' $TaskName 'Started' 'Scheduled task start was requested.'
    } else {
        $currentUserName = [Security.Principal.WindowsIdentity]::GetCurrent().Name
        if (-not [string]::Equals($resolvedRuntimeUser, $currentUserName, [System.StringComparison]::OrdinalIgnoreCase)) {
            throw "RegisterScheduledTask must remain enabled when the runtime user ('$resolvedRuntimeUser') differs from the installing user ('$currentUserName')."
        }

        if (-not (Test-Path -LiteralPath $agentExePath)) {
            throw "Agent executable not found: $agentExePath"
        }

        Start-Process -FilePath $agentExePath -ArgumentList @('watch', '--config', $configPath) | Out-Null
        Add-ReportItem 'AgentStart' $agentExePath 'Started' 'Agent process was started directly because scheduled task registration was disabled.'
    }

    Add-InstalledStateReport -InstallMode $InstallMode -TaskName $TaskName -ConfigPath $configPath -AgentExePath $agentExePath
    Add-ReportItem 'InstallResult' 'Install-PrintRxer' 'Completed' 'Install orchestration completed.'
    Save-InstallReport -Path $ReportPath -InstallMode $InstallMode -TaskName $TaskName -RuntimeUser $resolvedRuntimeUser -ConfigPath $configPath -AgentExePath $agentExePath

    Write-Host "Installed printRxer from $repoRoot"
    Write-Host "Config: $configPath"
    Write-Host "Agent task: $TaskName"
    Write-Host "Config template: $ConfigTemplate"
    Write-Host "Install mode: $InstallMode"
    Write-Host "Set as default printer: $([bool]$SetAsDefault)"
    Write-Host "Runtime user: $resolvedRuntimeUser"
    Write-Host "Per-user interactive agent: $([bool]$PerUserInteractiveAgent)"
    Write-Host "Report: $ReportPath"
} catch {
    Add-ReportItem 'InstallResult' 'Install-PrintRxer' 'Failed' $_.Exception.Message
    Save-InstallReport -Path $ReportPath -InstallMode $InstallMode -TaskName $TaskName -RuntimeUser $resolvedRuntimeUser -ConfigPath $configPath -AgentExePath $agentExePath
    Write-Host "Report: $ReportPath"
    throw
} finally {
    if ($transcriptStarted) {
        Stop-Transcript | Out-Null
    }
}
