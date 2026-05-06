[CmdletBinding()]
param(
    [string]$OutputDirectory,
    [string]$BundleName,
    [string]$ConfigPath,
    [string]$TaskName = 'PrintRxer Agent',
    [int]$LogTailLines = 250,
    [int]$EventLogHours = 48,
    [switch]$IncludeMetadata,
    [switch]$IncludeRecipientValidationDetails
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory = Join-Path $repoRoot 'bin\support'
}
if ([string]::IsNullOrWhiteSpace($BundleName)) {
    $BundleName = 'printRxer-support-' + (Get-Date -Format 'yyyyMMdd-HHmmss')
}
if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path $repoRoot 'config\printrxer.settings.json'
}

$bundleRoot = Join-Path $OutputDirectory $BundleName
$zipPath = Join-Path $OutputDirectory ($BundleName + '.zip')
$manifestPath = Join-Path $bundleRoot 'support-bundle-manifest.json'

function Add-Inclusion {
    param(
        [System.Collections.Generic.List[object]]$Items,
        [string]$RelativePath,
        [string]$Description,
        [string]$Sensitivity
    )

    $Items.Add([pscustomobject]@{
        RelativePath = $RelativePath
        Description = $Description
        Sensitivity = $Sensitivity
    }) | Out-Null
}

function Add-Exclusion {
    param(
        [System.Collections.Generic.List[object]]$Items,
        [string]$Name,
        [string]$Reason
    )

    $Items.Add([pscustomobject]@{
        Name = $Name
        Reason = $Reason
    }) | Out-Null
}

function Write-JsonFile {
    param(
        [string]$Path,
        [object]$Value
    )

    $parent = Split-Path -Parent $Path
    if (-not [string]::IsNullOrWhiteSpace($parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }

    $Value | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $Path -Encoding UTF8
}

function Write-TextFile {
    param(
        [string]$Path,
        [string[]]$Value
    )

    $parent = Split-Path -Parent $Path
    if (-not [string]::IsNullOrWhiteSpace($parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }

    $Value | Set-Content -LiteralPath $Path -Encoding UTF8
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

function Redact-Config {
    param([object]$Config)

    $copy = $Config | ConvertTo-Json -Depth 20 | ConvertFrom-Json
    if ($copy.Mail) {
        foreach ($propertyName in @('RecipientOverride', 'Cc', 'Bcc', 'SendUsingAccountSmtp')) {
            if ($copy.Mail.PSObject.Properties[$propertyName]) {
                $copy.Mail.$propertyName = '[redacted]'
            }
        }
    }

    return $copy
}

function Get-DirectorySummary {
    param([string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        return [pscustomobject]@{
            Path = $Path
            Exists = $false
        }
    }

    $files = @(Get-ChildItem -LiteralPath $Path -Recurse -File -Force -ErrorAction SilentlyContinue)
    $directories = @(Get-ChildItem -LiteralPath $Path -Recurse -Directory -Force -ErrorAction SilentlyContinue)
    $acl = Get-Acl -LiteralPath $Path
    $totalBytes = 0
    if ($files.Count -gt 0) {
        $measure = $files | Measure-Object -Property Length -Sum
        if ($measure -and $null -ne $measure.Sum) {
            $totalBytes = [int64]$measure.Sum
        }
    }
    return [pscustomobject]@{
        Path = $Path
        Exists = $true
        FileCount = $files.Count
        DirectoryCount = $directories.Count
        TotalBytes = $totalBytes
        AccessRulesProtected = $acl.AreAccessRulesProtected
        Owner = $acl.Owner
    }
}

function Get-SafeMetadataSummary {
    param([string]$ArchiveRoot)

    if (-not (Test-Path -LiteralPath $ArchiveRoot)) {
        return @()
    }

    $metadataFiles = @(Get-ChildItem -LiteralPath $ArchiveRoot -Recurse -File -Filter metadata.json -ErrorAction SilentlyContinue | Sort-Object LastWriteTimeUtc -Descending | Select-Object -First 25)
    foreach ($metadataFile in $metadataFiles) {
        try {
            $metadata = Get-Content -LiteralPath $metadataFile.FullName -Raw | ConvertFrom-Json
            [pscustomobject]@{
                RelativePath = $metadataFile.FullName.Substring($ArchiveRoot.Length).TrimStart('\')
                LastWriteTimeUtc = $metadataFile.LastWriteTimeUtc.ToString('o')
                JobId = if ($metadata.PSObject.Properties['JobId']) { $metadata.JobId } else { $null }
                Status = if ($metadata.PSObject.Properties['Status']) { $metadata.Status } else { $null }
                SelectionWindowRequired = if ($metadata.PSObject.Properties['SelectionWindowRequired']) { $metadata.SelectionWindowRequired } else { $null }
                ManualSelectionAction = if ($metadata.PSObject.Properties['ManualSelectionAction']) { $metadata.ManualSelectionAction } else { $null }
                PayloadDisposition = if ($metadata.PSObject.Properties['PayloadDisposition']) { $metadata.PayloadDisposition } else { $null }
                RecoveryReviewRequired = if ($metadata.PSObject.Properties['RecoveryReviewRequired']) { $metadata.RecoveryReviewRequired } else { $null }
                RecoveryReason = if ($metadata.PSObject.Properties['RecoveryReason']) { $metadata.RecoveryReason } else { $null }
            }
        } catch {
            [pscustomobject]@{
                RelativePath = $metadataFile.FullName.Substring($ArchiveRoot.Length).TrimStart('\')
                LastWriteTimeUtc = $metadataFile.LastWriteTimeUtc.ToString('o')
                Error = $_.Exception.Message
            }
        }
    }
}

function Get-EventLogSummary {
    param([int]$Hours)

    $since = (Get-Date).AddHours(-1 * $Hours)
    try {
        @(Get-WinEvent -FilterHashtable @{ LogName = 'Application'; StartTime = $since } -ErrorAction Stop |
            Where-Object { $_.ProviderName -match 'PrintRxer|\.NET Runtime|Application Error' -and $_.Message -match 'PrintRxer' } |
            Select-Object -First 50 TimeCreated, Id, LevelDisplayName, ProviderName, Message)
    } catch {
        @([pscustomobject]@{
            Error = $_.Exception.Message
        })
    }
}

Remove-Item -LiteralPath $bundleRoot -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item -LiteralPath $zipPath -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Path $bundleRoot -Force | Out-Null

$included = New-Object System.Collections.Generic.List[object]
$excluded = New-Object System.Collections.Generic.List[object]
$warnings = New-Object System.Collections.Generic.List[string]

Add-Exclusion $excluded 'PDF/XPS/spool payload files' 'Payload files can contain PHI and are not collected by this support bundle.'
Add-Exclusion $excluded 'Archive folders' 'Archive folders are not copied wholesale; only optional metadata summaries are collected.'
Add-Exclusion $excluded 'Full recipient workbook or CSV' 'Recipient data is governed address data and is not copied by default.'
Add-Exclusion $excluded 'Outlook messages and attachments' 'Outlook content may contain PHI and remains outside this bundle.'

$config = $null
$workingRoot = Join-Path $env:ProgramData 'printRxer'
$recipientSource = Join-Path $workingRoot 'data\recipients'
$configDirectory = Split-Path -Parent $ConfigPath
if (Test-Path -LiteralPath $ConfigPath) {
    $config = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
    if ($config.Paths -and $config.Paths.WorkingRoot) {
        $workingRoot = Resolve-ConfiguredPath -Path ([string]$config.Paths.WorkingRoot) -BaseDirectory $configDirectory
    }
    if ($config.Paths -and $config.Paths.RecipientsCsvPath) {
        $recipientSource = Resolve-ConfiguredPath -Path ([string]$config.Paths.RecipientsCsvPath) -BaseDirectory $configDirectory
    }

    Write-JsonFile -Path (Join-Path $bundleRoot 'config-redacted.json') -Value (Redact-Config -Config $config)
    Add-Inclusion $included 'config-redacted.json' 'Configuration with mail recipient/account fields redacted.' 'Low to moderate; review before sharing.'
} else {
    $warnings.Add("Config not found: $ConfigPath") | Out-Null
}

$logDirectory = Join-Path $workingRoot 'logs'
$agentLog = Join-Path $logDirectory 'printrxer-agent.log'
if (Test-Path -LiteralPath $agentLog) {
    $logTailPath = Join-Path $bundleRoot 'logs\printrxer-agent-tail.txt'
    Write-TextFile -Path $logTailPath -Value @(Get-Content -LiteralPath $agentLog -Tail $LogTailLines)
    Add-Inclusion $included 'logs\printrxer-agent-tail.txt' "Last $LogTailLines agent log lines." 'Potentially sensitive; may include recipient names/addresses or job IDs.'
} else {
    $warnings.Add("Agent log not found: $agentLog") | Out-Null
}

$installedReport = Join-Path $bundleRoot 'checks\installed-state-report.json'
& (Join-Path $PSScriptRoot 'Test-PrintRxerInstalledState.ps1') -InstallMode CustomPrintStack -ReportPath $installedReport
Add-Inclusion $included 'checks\installed-state-report.json' 'Installed-state verifier output.' 'Low.'

$agentExe = Join-Path $repoRoot 'bin\PrintRxer.Agent.exe'
if (Test-Path -LiteralPath $agentExe) {
    $selfTestPath = Join-Path $bundleRoot 'checks\self-test.txt'
    & $agentExe self-test --config $ConfigPath --output $selfTestPath | Out-Null
    Add-Inclusion $included 'checks\self-test.txt' 'Agent self-test output.' 'Low to moderate.'

    $recipientValidationPath = Join-Path $bundleRoot 'checks\recipient-validation-summary.txt'
    & $agentExe validate-recipients --config $ConfigPath --max-age-days 30 --output $recipientValidationPath | Out-Null
    Add-Inclusion $included 'checks\recipient-validation-summary.txt' 'Recipient validation summary. Full recipient source is not copied.' 'May include recipient names/emails in duplicate/error messages.'
    $recipientGovernancePath = Join-Path $bundleRoot 'checks\recipient-governance-report.json'
    & (Join-Path $PSScriptRoot 'New-PrintRxerRecipientGovernanceReport.ps1') -ConfigPath $ConfigPath -ReportPath $recipientGovernancePath | Out-Null
    Add-Inclusion $included 'checks\recipient-governance-report.json' 'Recipient source governance summary with file hash, freshness, row counts, and quality counts; full recipient rows are not copied.' 'Low to moderate; contains recipient source path and hash but not full rows.'
    if (-not $IncludeRecipientValidationDetails) {
        Add-Exclusion $excluded 'Full recipient validation details beyond command output' 'The full recipient source file is not copied. Use local review when recipient-data inspection is required.'
    }
} else {
    $warnings.Add("Agent executable not found: $agentExe") | Out-Null
}

$task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
$taskInfo = Get-ScheduledTaskInfo -TaskName $TaskName -ErrorAction SilentlyContinue
Write-JsonFile -Path (Join-Path $bundleRoot 'machine\scheduled-task-summary.json') -Value ([pscustomobject]@{
    TaskName = $TaskName
    Present = $null -ne $task
    State = if ($task) { $task.State.ToString() } else { $null }
    Actions = if ($task) { @($task.Actions | ForEach-Object { [pscustomobject]@{ Execute = $_.Execute; Arguments = $_.Arguments; WorkingDirectory = $_.WorkingDirectory } }) } else { @() }
    Triggers = if ($task) { @($task.Triggers | ForEach-Object { [pscustomobject]@{ Enabled = $_.Enabled; StartBoundary = $_.StartBoundary; Repetition = $_.Repetition } }) } else { @() }
    LastRunTime = if ($taskInfo) { $taskInfo.LastRunTime } else { $null }
    LastTaskResult = if ($taskInfo) { $taskInfo.LastTaskResult } else { $null }
    NextRunTime = if ($taskInfo) { $taskInfo.NextRunTime } else { $null }
    NumberOfMissedRuns = if ($taskInfo) { $taskInfo.NumberOfMissedRuns } else { $null }
})
Add-Inclusion $included 'machine\scheduled-task-summary.json' 'Scheduled task definition and runtime summary.' 'Low.'

$printer = Get-Printer -Name 'printRxer' -ErrorAction SilentlyContinue
$port = Get-PrinterPort -Name 'printrx:' -ErrorAction SilentlyContinue
$driver = Get-PrinterDriver -Name 'PrintRxer XPS Driver' -ErrorAction SilentlyContinue
Write-JsonFile -Path (Join-Path $bundleRoot 'machine\printer-stack-summary.json') -Value ([pscustomobject]@{
    Printer = if ($printer) { [pscustomobject]@{ Name = $printer.Name; DriverName = $printer.DriverName; PortName = $printer.PortName; JobCount = $printer.JobCount; Shared = $printer.Shared; Published = $printer.Published } } else { $null }
    Port = if ($port) { [pscustomobject]@{ Name = $port.Name; PortMonitor = $port.PortMonitor; Description = $port.Description } } else { $null }
    Driver = if ($driver) { [pscustomobject]@{ Name = $driver.Name; Manufacturer = $driver.Manufacturer; DriverVersion = $driver.DriverVersion; MajorVersion = $driver.MajorVersion } } else { $null }
    MonitorRegistryPresent = Test-Path -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Control\Print\Monitors\PrintRxer Port Monitor'
    MonitorDllPresent = Test-Path -LiteralPath (Join-Path $env:WINDIR 'System32\PrintRxerPortMonitor.dll')
})
Add-Inclusion $included 'machine\printer-stack-summary.json' 'Printer, port, driver, monitor registry, and monitor DLL presence summary.' 'Low.'

Write-JsonFile -Path (Join-Path $bundleRoot 'machine\directory-summary.json') -Value ([pscustomobject]@{
    WorkingRoot = Get-DirectorySummary -Path $workingRoot
    LogDirectory = Get-DirectorySummary -Path $logDirectory
    RecipientSource = Get-DirectorySummary -Path $recipientSource
    Incoming = Get-DirectorySummary -Path (Join-Path $workingRoot 'incoming')
    Processing = Get-DirectorySummary -Path (Join-Path $workingRoot 'processing')
    Archive = Get-DirectorySummary -Path (Join-Path $workingRoot 'archive')
})
Add-Inclusion $included 'machine\directory-summary.json' 'Directory counts, sizes, ACL protection, and ownership summary without file contents.' 'Low.'

$eventLogSummary = @(Get-EventLogSummary -Hours $EventLogHours)
Write-JsonFile -Path (Join-Path $bundleRoot 'machine\event-log-summary.json') -Value ([pscustomobject]@{
    EventLogHours = $EventLogHours
    Events = @($eventLogSummary)
})
Add-Inclusion $included 'machine\event-log-summary.json' "Recent Application event log entries mentioning PrintRxer from the last $EventLogHours hours." 'Potentially sensitive in exception messages; review before sharing.'

if ($IncludeMetadata) {
    Write-JsonFile -Path (Join-Path $bundleRoot 'metadata-summary.json') -Value (Get-SafeMetadataSummary -ArchiveRoot (Join-Path $workingRoot 'archive'))
    Add-Inclusion $included 'metadata-summary.json' 'Recent metadata summaries with recipient and message fields omitted.' 'Moderate; may contain job IDs/status timings.'
} else {
    Add-Exclusion $excluded 'Per-job metadata summaries' 'Skipped by default. Rerun with -IncludeMetadata if support needs metadata status summaries.'
}

Write-TextFile -Path (Join-Path $bundleRoot 'README-SUPPORT-BUNDLE.txt') -Value @(
    'printRxer support bundle',
    '',
    'This bundle is intended for support triage.',
    'It deliberately excludes prescription PDFs, XPS spool payloads, full archive folders, Outlook messages, and the full recipient workbook/CSV.',
    'Review contents before sharing outside the local support chain because logs and summaries may still contain sensitive operational details.',
    '',
    'Primary files:',
    '  - support-bundle-manifest.json',
    '  - config-redacted.json',
    '  - logs\printrxer-agent-tail.txt',
    '  - checks\installed-state-report.json',
    '  - checks\self-test.txt',
    '  - checks\recipient-validation-summary.txt',
    '  - machine\*.json'
)
Add-Inclusion $included 'README-SUPPORT-BUNDLE.txt' 'Human-readable bundle handling note.' 'Low.'

$manifest = [pscustomobject]@{
    Tool = 'New-PrintRxerSupportBundle'
    GeneratedAt = (Get-Date).ToString('o')
    MachineName = $env:COMPUTERNAME
    UserName = [Security.Principal.WindowsIdentity]::GetCurrent().Name
    ConfigPath = $ConfigPath
    WorkingRoot = $workingRoot
    LogTailLines = $LogTailLines
    EventLogHours = $EventLogHours
    Included = @($included.ToArray())
    Excluded = @($excluded.ToArray())
    Warnings = @($warnings.ToArray())
}
Write-JsonFile -Path $manifestPath -Value $manifest

Compress-Archive -Path (Join-Path $bundleRoot '*') -DestinationPath $zipPath -Force

Write-Host "Support bundle folder: $bundleRoot"
Write-Host "Support bundle zip: $zipPath"
Write-Host "Manifest: $manifestPath"
