[CmdletBinding()]
param(
    [string]$OutputRoot,
    [string]$BuildOutputPath,
    [string]$ReportPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($OutputRoot)) {
    $OutputRoot = Join-Path $repoRoot 'tmp\failure-mode-test'
} elseif (-not [System.IO.Path]::IsPathRooted($OutputRoot)) {
    $OutputRoot = Join-Path $repoRoot $OutputRoot
}
$OutputRoot = [System.IO.Path]::GetFullPath($OutputRoot)
if ([string]::IsNullOrWhiteSpace($BuildOutputPath)) {
    $BuildOutputPath = Join-Path $OutputRoot 'PrintRxer.Agent.failuretest.exe'
} elseif (-not [System.IO.Path]::IsPathRooted($BuildOutputPath)) {
    $BuildOutputPath = [System.IO.Path]::GetFullPath((Join-Path $repoRoot $BuildOutputPath))
}
if ([string]::IsNullOrWhiteSpace($ReportPath)) {
    $ReportPath = Join-Path $OutputRoot 'failure-mode-report.json'
} elseif (-not [System.IO.Path]::IsPathRooted($ReportPath)) {
    $ReportPath = [System.IO.Path]::GetFullPath((Join-Path $repoRoot $ReportPath))
}

function Add-Result {
    param(
        [System.Collections.Generic.List[object]]$Results,
        [string]$Name,
        [bool]$Passed,
        [string]$Details
    )

    $Results.Add([pscustomobject]@{
        Name = $Name
        Status = if ($Passed) { 'Passed' } else { 'Failed' }
        Details = $Details
    }) | Out-Null
}

function Write-Utf8NoBom {
    param(
        [string]$Path,
        [string]$Value
    )

    $directory = Split-Path -Parent $Path
    if (-not [string]::IsNullOrWhiteSpace($directory)) {
        New-Item -ItemType Directory -Path $directory -Force | Out-Null
    }

    $encoding = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Path, $Value, $encoding)
}

function New-TestConfig {
    param(
        [string]$Root,
        [string]$RecipientPath,
        [int]$MetadataGraceSeconds = 0,
        [long]$MinimumFreeDiskBytes = 1,
        [long]$MaxInputBytes = 104857600,
        [int]$PickerTimeoutSeconds = 1,
        [bool]$RequireJobOwnerMatch = $false,
        [long]$MaxLogBytes = 10485760,
        [int]$MaxLogFiles = 5
    )

    $workingRoot = Join-Path $Root 'working'
    $configPath = Join-Path $Root 'printrxer.settings.json'
    $json = @"
{
  "Printer": {
    "Name": "printRxer",
    "DriverName": "PrintRxer XPS Driver",
    "PortName": "printrx:"
  },
  "Paths": {
    "WorkingRoot": "$(($workingRoot -replace '\\', '\\'))",
    "RecipientsCsvPath": "$(($RecipientPath -replace '\\', '\\'))"
  },
  "Recipients": {
    "NameColumn": "Name",
    "EmailColumn": "Email",
    "MatchTermsColumn": "Aliases",
    "ActiveColumn": "Active",
    "AliasSeparator": ";",
    "PreferredFilePrefix": "recipients",
    "MinimumAliasLength": 3
  },
  "Mail": {
    "SendMode": "Display",
    "UnmatchedMode": "Archive",
    "AllowDirectSend": false,
    "RecipientOverride": "",
    "Cc": "",
    "Bcc": "",
    "SubjectTemplate": "Test",
    "BodyTemplate": "Test",
    "AttachmentNameTemplate": "Rx-{GeneratedAtFile}.pdf",
    "CustomMessage": "",
    "SendUsingAccountSmtp": ""
  },
  "Rendering": {
    "Dpi": 150,
    "JpegQuality": 85
  },
  "Processing": {
    "PollIntervalSeconds": 1,
    "PickerInactivityTimeoutSeconds": $PickerTimeoutSeconds,
    "ArchiveRetentionDays": 0,
    "MinimumFreeDiskBytes": $MinimumFreeDiskBytes,
    "MaxInputBytes": $MaxInputBytes,
    "MaxPageCount": 250,
    "MaxRenderedPixelsPerPage": 50000000,
    "JobPreparationTimeoutSeconds": 5,
    "RenderTimeoutSeconds": 5,
    "MetadataGraceSeconds": $MetadataGraceSeconds,
    "RequireJobOwnerMatch": $($RequireJobOwnerMatch.ToString().ToLowerInvariant())
  },
  "Logging": {
    "VerboseConsole": true,
    "MaxLogBytes": $MaxLogBytes,
    "MaxLogFiles": $MaxLogFiles
  }
}
"@
    Write-Utf8NoBom -Path $configPath -Value $json
    return $configPath
}

function Invoke-Agent {
    param(
        [string[]]$Arguments
    )

    $previousErrorActionPreference = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        $output = & $BuildOutputPath @Arguments 2>&1
    } finally {
        $ErrorActionPreference = $previousErrorActionPreference
    }
    [pscustomobject]@{
        ExitCode = $LASTEXITCODE
        Output = ($output -join [Environment]::NewLine)
    }
}

if (Test-Path -LiteralPath $OutputRoot) {
    Remove-Item -LiteralPath $OutputRoot -Recurse -Force
}
New-Item -ItemType Directory -Path $OutputRoot -Force | Out-Null

& (Join-Path $PSScriptRoot 'Build-PrintRxerAgent.ps1') -OutputPath $BuildOutputPath

$results = New-Object System.Collections.Generic.List[object]

$validRecipients = Join-Path $OutputRoot 'valid-recipients.csv'
Write-Utf8NoBom -Path $validRecipients -Value "Name,Email,Aliases,Active`r`nTest Pharmacy,test.pharmacy@example.test,test,true`r`n"

$invalidRecipients = Join-Path $OutputRoot 'invalid-recipients.csv'
Write-Utf8NoBom -Path $invalidRecipients -Value "Name,Email,Aliases,Active`r`nBroken Pharmacy,not-an-email,broken,true`r`n"
$invalidConfig = New-TestConfig -Root (Join-Path $OutputRoot 'invalid-recipient') -RecipientPath $invalidRecipients
$invalidResult = Invoke-Agent -Arguments @('validate-recipients', '--config', $invalidConfig, '--max-age-days', '30')
Add-Result $results 'Invalid recipient email fails validation' ($invalidResult.ExitCode -ne 0 -and $invalidResult.Output -match 'InvalidEmail') $invalidResult.Output

$missingConfig = New-TestConfig -Root (Join-Path $OutputRoot 'missing-recipient') -RecipientPath (Join-Path $OutputRoot 'does-not-exist.csv')
$missingResult = Invoke-Agent -Arguments @('self-test', '--config', $missingConfig)
Add-Result $results 'Missing recipient source is reported' ($missingResult.ExitCode -ne 0 -and $missingResult.Output -match 'Recipient data') $missingResult.Output

$staleRecipients = Join-Path $OutputRoot 'stale-recipients.csv'
Copy-Item -LiteralPath $validRecipients -Destination $staleRecipients -Force
(Get-Item -LiteralPath $staleRecipients).LastWriteTime = (Get-Date).AddDays(-90)
$staleConfig = New-TestConfig -Root (Join-Path $OutputRoot 'stale-recipient') -RecipientPath $staleRecipients
$staleResult = Invoke-Agent -Arguments @('validate-recipients', '--config', $staleConfig, '--max-age-days', '30')
Add-Result $results 'Stale recipient source is a warning, not an error' ($staleResult.ExitCode -eq 0 -and $staleResult.Output -match 'StaleFile') $staleResult.Output

$metadataRoot = Join-Path $OutputRoot 'missing-metadata'
$metadataConfig = New-TestConfig -Root $metadataRoot -RecipientPath $validRecipients -MetadataGraceSeconds 0
$incomingJob = Join-Path (Join-Path $metadataRoot 'working\incoming') 'job-missing-metadata'
New-Item -ItemType Directory -Path $incomingJob -Force | Out-Null
Write-Utf8NoBom -Path (Join-Path $incomingJob 'job.xps') -Value 'not an xps package'
$metadataResult = Invoke-Agent -Arguments @('process-once', '--config', $metadataConfig)
$failedArchive = Get-ChildItem -LiteralPath (Join-Path $metadataRoot 'working\archive\failed') -Directory -ErrorAction SilentlyContinue | Select-Object -First 1
$failedMetadataPath = if ($failedArchive) { Join-Path $failedArchive.FullName 'metadata.json' } else { $null }
$failedMetadata = if ($failedMetadataPath -and (Test-Path -LiteralPath $failedMetadataPath)) { Get-Content -LiteralPath $failedMetadataPath -Raw } else { '' }
Add-Result $results 'Missing metadata job fails closed to metadata-only archive' ($metadataResult.ExitCode -eq 0 -and $failedMetadata -match 'missing metadata.json' -and $failedMetadata -match 'MetadataOnly') ($metadataResult.Output + [Environment]::NewLine + $failedMetadata)

$maxBytesRoot = Join-Path $OutputRoot 'max-input'
$maxBytesConfig = New-TestConfig -Root $maxBytesRoot -RecipientPath $validRecipients -MaxInputBytes 10
$maxBytesJob = Join-Path (Join-Path $maxBytesRoot 'working\incoming') 'job-too-large'
New-Item -ItemType Directory -Path $maxBytesJob -Force | Out-Null
Write-Utf8NoBom -Path (Join-Path $maxBytesJob 'metadata.json') -Value '{"JobId":"job-too-large"}'
Write-Utf8NoBom -Path (Join-Path $maxBytesJob 'job.xps') -Value 'this payload is deliberately larger than ten bytes'
$maxBytesResult = Invoke-Agent -Arguments @('process-once', '--config', $maxBytesConfig)
$maxBytesArchive = Get-ChildItem -LiteralPath (Join-Path $maxBytesRoot 'working\archive\failed') -Directory -ErrorAction SilentlyContinue | Select-Object -First 1
$maxBytesMetadataPath = if ($maxBytesArchive) { Join-Path $maxBytesArchive.FullName 'metadata.json' } else { $null }
$maxBytesMetadata = if ($maxBytesMetadataPath -and (Test-Path -LiteralPath $maxBytesMetadataPath)) { Get-Content -LiteralPath $maxBytesMetadataPath -Raw } else { '' }
Add-Result $results 'Oversized input fails closed before rendering' ($maxBytesResult.ExitCode -eq 0 -and $maxBytesMetadata -match 'exceeds the configured maximum' -and $maxBytesMetadata -match 'MetadataOnly') ($maxBytesResult.Output + [Environment]::NewLine + $maxBytesMetadata)

$ownerRoot = Join-Path $OutputRoot 'owner-filter'
$ownerConfig = New-TestConfig -Root $ownerRoot -RecipientPath $validRecipients -RequireJobOwnerMatch $true
$otherOwnerJob = Join-Path (Join-Path $ownerRoot 'working\incoming') 'job-other-owner'
New-Item -ItemType Directory -Path $otherOwnerJob -Force | Out-Null
Write-Utf8NoBom -Path (Join-Path $otherOwnerJob 'metadata.json') -Value '{"JobId":"job-other-owner","SubmittingUserSid":"S-1-5-21-0000000000-0000000000-0000000000-9999","SubmittingUser":"OTHER\\User"}'
Write-Utf8NoBom -Path (Join-Path $otherOwnerJob 'job.xps') -Value 'not an xps package'
$otherOwnerResult = Invoke-Agent -Arguments @('process-once', '--config', $ownerConfig)
$otherOwnerArchives = @(
    Get-ChildItem -LiteralPath (Join-Path $ownerRoot 'working\archive\drafts') -Directory -ErrorAction SilentlyContinue
    Get-ChildItem -LiteralPath (Join-Path $ownerRoot 'working\archive\sent') -Directory -ErrorAction SilentlyContinue
    Get-ChildItem -LiteralPath (Join-Path $ownerRoot 'working\archive\unmatched') -Directory -ErrorAction SilentlyContinue
    Get-ChildItem -LiteralPath (Join-Path $ownerRoot 'working\archive\failed') -Directory -ErrorAction SilentlyContinue
)
Add-Result $results 'Owner-filtered job for another user is ignored' ($otherOwnerResult.ExitCode -eq 0 -and (Test-Path -LiteralPath $otherOwnerJob) -and @($otherOwnerArchives).Count -eq 0 -and $otherOwnerResult.Output -match 'belongs to another Windows user') $otherOwnerResult.Output

$currentSid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
$currentOwnerJob = Join-Path (Join-Path $ownerRoot 'working\incoming') 'job-current-owner'
New-Item -ItemType Directory -Path $currentOwnerJob -Force | Out-Null
Write-Utf8NoBom -Path (Join-Path $currentOwnerJob 'metadata.json') -Value ('{{"JobId":"job-current-owner","SubmittingUserSid":"{0}","SubmittingUser":"{1}"}}' -f $currentSid, ([Security.Principal.WindowsIdentity]::GetCurrent().Name -replace '\\', '\\'))
Write-Utf8NoBom -Path (Join-Path $currentOwnerJob 'job.xps') -Value 'not an xps package'
$currentOwnerResult = Invoke-Agent -Arguments @('process-once', '--config', $ownerConfig)
$currentOwnerArchive = Get-ChildItem -LiteralPath (Join-Path $ownerRoot 'working\archive\failed') -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'job-current-owner*' } | Select-Object -First 1
Add-Result $results 'Owner-filtered job for current user is eligible' ($currentOwnerResult.ExitCode -eq 0 -and $currentOwnerArchive -and (Test-Path -LiteralPath $otherOwnerJob)) $currentOwnerResult.Output

$ownerlessIncomingRoot = Join-Path $OutputRoot 'ownerless-incoming'
$ownerlessIncomingConfig = New-TestConfig -Root $ownerlessIncomingRoot -RecipientPath $validRecipients -RequireJobOwnerMatch $true
$ownerlessIncomingJob = Join-Path (Join-Path $ownerlessIncomingRoot 'working\incoming') 'job-ownerless-incoming'
New-Item -ItemType Directory -Path $ownerlessIncomingJob -Force | Out-Null
Write-Utf8NoBom -Path (Join-Path $ownerlessIncomingJob 'metadata.json') -Value '{"JobId":"job-ownerless-incoming"}'
Write-Utf8NoBom -Path (Join-Path $ownerlessIncomingJob 'job.xps') -Value 'not an xps package'
$ownerlessIncomingResult = Invoke-Agent -Arguments @('process-once', '--config', $ownerlessIncomingConfig)
$ownerlessIncomingArchive = Get-ChildItem -LiteralPath (Join-Path $ownerlessIncomingRoot 'working\archive\failed') -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'job-ownerless-incoming*' } | Select-Object -First 1
$ownerlessIncomingMetadataPath = if ($ownerlessIncomingArchive) { Join-Path $ownerlessIncomingArchive.FullName 'metadata.json' } else { $null }
$ownerlessIncomingMetadata = if ($ownerlessIncomingMetadataPath -and (Test-Path -LiteralPath $ownerlessIncomingMetadataPath)) { Get-Content -LiteralPath $ownerlessIncomingMetadataPath -Raw } else { '' }
$ownerlessIncomingDrafts = @(Get-ChildItem -LiteralPath (Join-Path $ownerlessIncomingRoot 'working\archive\drafts') -Directory -ErrorAction SilentlyContinue)
$ownerlessIncomingSent = @(Get-ChildItem -LiteralPath (Join-Path $ownerlessIncomingRoot 'working\archive\sent') -Directory -ErrorAction SilentlyContinue)
$ownerlessIncomingPayloads = if ($ownerlessIncomingArchive) { @(Get-ChildItem -LiteralPath $ownerlessIncomingArchive.FullName -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -in @('.xps', '.oxps', '.pdf', '.txt') }) } else { @() }
Add-Result $results 'Owner-match mode fails closed ownerless incoming job' (
    $ownerlessIncomingResult.ExitCode -eq 0 -and
    $ownerlessIncomingArchive -and
    $ownerlessIncomingMetadata -match 'OwnerMetadataMissing|submitting-user metadata' -and
    $ownerlessIncomingMetadata -match 'MetadataOnly' -and
    @($ownerlessIncomingDrafts).Count -eq 0 -and
    @($ownerlessIncomingSent).Count -eq 0 -and
    @($ownerlessIncomingPayloads).Count -eq 0
) ($ownerlessIncomingResult.Output + [Environment]::NewLine + $ownerlessIncomingMetadata)

$ownerlessStagingRoot = Join-Path $OutputRoot 'ownerless-staging'
$ownerlessStagingConfig = New-TestConfig -Root $ownerlessStagingRoot -RecipientPath $validRecipients -RequireJobOwnerMatch $true
$ownerlessStagingJob = Join-Path (Join-Path $ownerlessStagingRoot 'working\spool') 'job-ownerless-staging'
New-Item -ItemType Directory -Path $ownerlessStagingJob -Force | Out-Null
Write-Utf8NoBom -Path (Join-Path $ownerlessStagingJob 'metadata.json') -Value '{"JobId":"job-ownerless-staging"}'
$ownerlessStagingResult = Invoke-Agent -Arguments @('process-once', '--config', $ownerlessStagingConfig)
$ownerlessStagingArchive = Get-ChildItem -LiteralPath (Join-Path $ownerlessStagingRoot 'working\archive\failed') -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'job-ownerless-staging*' } | Select-Object -First 1
$ownerlessStagingMetadataPath = if ($ownerlessStagingArchive) { Join-Path $ownerlessStagingArchive.FullName 'metadata.json' } else { $null }
$ownerlessStagingMetadata = if ($ownerlessStagingMetadataPath -and (Test-Path -LiteralPath $ownerlessStagingMetadataPath)) { Get-Content -LiteralPath $ownerlessStagingMetadataPath -Raw } else { '' }
$ownerlessStagingDrafts = @(Get-ChildItem -LiteralPath (Join-Path $ownerlessStagingRoot 'working\archive\drafts') -Directory -ErrorAction SilentlyContinue)
$ownerlessStagingSent = @(Get-ChildItem -LiteralPath (Join-Path $ownerlessStagingRoot 'working\archive\sent') -Directory -ErrorAction SilentlyContinue)
Add-Result $results 'Owner-match mode fails closed ownerless staging job' (
    $ownerlessStagingResult.ExitCode -eq 0 -and
    $ownerlessStagingArchive -and
    -not (Test-Path -LiteralPath $ownerlessStagingJob) -and
    $ownerlessStagingMetadata -match 'OwnerMetadataMissing|submitting-user metadata' -and
    $ownerlessStagingMetadata -match 'MetadataOnly' -and
    @($ownerlessStagingDrafts).Count -eq 0 -and
    @($ownerlessStagingSent).Count -eq 0
) ($ownerlessStagingResult.Output + [Environment]::NewLine + $ownerlessStagingMetadata)

$lateRoot = Join-Path $OutputRoot 'late-terminal'
$lateConfig = New-TestConfig -Root $lateRoot -RecipientPath $validRecipients
$lateFailedRoot = Join-Path $lateRoot 'working\archive\failed'
New-Item -ItemType Directory -Path (Join-Path $lateFailedRoot 'job-late-terminal') -Force | Out-Null
Write-Utf8NoBom -Path (Join-Path $lateFailedRoot 'job-late-terminal\metadata.json') -Value '{"JobId":"job-late-terminal","Status":"PickerTimedOut","ArchiveContents":"MetadataOnly"}'
$lateIncomingJob = Join-Path (Join-Path $lateRoot 'working\incoming') 'job-late-terminal'
New-Item -ItemType Directory -Path $lateIncomingJob -Force | Out-Null
Write-Utf8NoBom -Path (Join-Path $lateIncomingJob 'metadata.json') -Value '{"JobId":"job-late-terminal","SubmittingUser":"TEST\\User"}'
Write-Utf8NoBom -Path (Join-Path $lateIncomingJob 'job.xps') -Value 'late payload'
$lateResult = Invoke-Agent -Arguments @('process-once', '--config', $lateConfig)
$lateArchives = @(Get-ChildItem -LiteralPath $lateFailedRoot -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'job-late-terminal*' })
$lateDuplicateArchive = $lateArchives | Where-Object { $_.Name -ne 'job-late-terminal' } | Select-Object -First 1
$lateMetadataPath = if ($lateDuplicateArchive) { Join-Path $lateDuplicateArchive.FullName 'metadata.json' } else { $null }
$lateMetadata = if ($lateMetadataPath -and (Test-Path -LiteralPath $lateMetadataPath)) { Get-Content -LiteralPath $lateMetadataPath -Raw } else { '' }
$latePayloads = if ($lateDuplicateArchive) { @(Get-ChildItem -LiteralPath $lateDuplicateArchive.FullName -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -in @('.xps', '.oxps', '.pdf', '.txt') }) } else { @() }
Add-Result $results 'Late incoming payload after terminal archive fails closed' (
    $lateResult.ExitCode -eq 0 -and
    $lateDuplicateArchive -and
    -not (Test-Path -LiteralPath $lateIncomingJob) -and
    $lateMetadata -match 'LateIncomingAfterTerminalArchive' -and
    $lateMetadata -match 'MetadataOnly' -and
    @($latePayloads).Count -eq 0
) ($lateResult.Output + [Environment]::NewLine + $lateMetadata)

$logRotationRoot = Join-Path $OutputRoot 'log-rotation'
$logRotationConfig = New-TestConfig -Root $logRotationRoot -RecipientPath $validRecipients -MaxLogBytes 900 -MaxLogFiles 2
$logDirectory = Join-Path $logRotationRoot 'working\logs'
New-Item -ItemType Directory -Path $logDirectory -Force | Out-Null
$activeLog = Join-Path $logDirectory 'printrxer-agent.log'
$rotatedOne = Join-Path $logDirectory 'printrxer-agent.1.log'
$rotatedTwo = Join-Path $logDirectory 'printrxer-agent.2.log'
Write-Utf8NoBom -Path $activeLog -Value ('A' * 1024)
Write-Utf8NoBom -Path $rotatedOne -Value 'previous-one'
Write-Utf8NoBom -Path $rotatedTwo -Value 'previous-two'
$logRotationResult = Invoke-Agent -Arguments @('process-once', '--config', $logRotationConfig)
$activeLogText = if (Test-Path -LiteralPath $activeLog) { Get-Content -LiteralPath $activeLog -Raw } else { '' }
$rotatedOneText = if (Test-Path -LiteralPath $rotatedOne) { Get-Content -LiteralPath $rotatedOne -Raw } else { '' }
$rotatedThree = Join-Path $logDirectory 'printrxer-agent.3.log'
Add-Result $results 'Agent log rotation caps local logs' (
    $logRotationResult.ExitCode -eq 0 -and
    (Test-Path -LiteralPath $rotatedOne) -and
    (Test-Path -LiteralPath $rotatedTwo) -and
    -not (Test-Path -LiteralPath $rotatedThree) -and
    $rotatedOneText -match 'A{128}' -and
    $activeLogText -match 'Worker started in process-once mode'
) ($logRotationResult.Output + [Environment]::NewLine + "ActiveLog=" + $activeLog + [Environment]::NewLine + "RotatedOne=" + $rotatedOne)

$failed = @($results | Where-Object { $_.Status -eq 'Failed' })
$parent = Split-Path -Parent $ReportPath
if (-not [string]::IsNullOrWhiteSpace($parent)) {
    New-Item -ItemType Directory -Path $parent -Force | Out-Null
}
[pscustomobject]@{
    Tool = 'Test-PrintRxerFailureModes'
    GeneratedAt = (Get-Date).ToString('o')
    Passed = $failed.Count -eq 0
    Results = @($results.ToArray())
} | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $ReportPath -Encoding UTF8

foreach ($result in $results) {
    $prefix = if ($result.Status -eq 'Passed') { 'PASS' } else { 'FAIL' }
    Write-Host ("[{0}] {1}" -f $prefix, $result.Name)
}
Write-Host "Report: $ReportPath"

if ($failed.Count -gt 0) {
    exit 1
}
