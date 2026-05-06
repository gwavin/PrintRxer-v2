[CmdletBinding()]
param(
    [string]$OutputRoot,
    [string]$BuildOutputPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot

function Resolve-FullPath {
    param(
        [string]$BasePath,
        [string]$Path
    )

    if ([System.IO.Path]::IsPathRooted($Path)) {
        return [System.IO.Path]::GetFullPath($Path)
    }

    return [System.IO.Path]::GetFullPath((Join-Path $BasePath $Path))
}

if ([string]::IsNullOrWhiteSpace($OutputRoot)) {
    $OutputRoot = Join-Path $repoRoot 'tmp\mail-template-test'
}
if ([string]::IsNullOrWhiteSpace($BuildOutputPath)) {
    $BuildOutputPath = Join-Path $OutputRoot 'build\PrintRxer.Agent.mailtemplate.exe'
}

$OutputRoot = Resolve-FullPath -BasePath $repoRoot -Path $OutputRoot
$BuildOutputPath = Resolve-FullPath -BasePath $repoRoot -Path $BuildOutputPath

$workingRoot = Join-Path $OutputRoot 'working'
$dataRoot = Join-Path $OutputRoot 'data'
$configPath = Join-Path $OutputRoot 'config.json'
$recipientPath = Join-Path $dataRoot 'recipients.csv'
$reportPath = Join-Path $OutputRoot 'manual-picker-policy-report.txt'

Remove-Item -LiteralPath $OutputRoot -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Path $OutputRoot, $workingRoot, $dataRoot -Force | Out-Null

$uniqueSuffix = [System.Guid]::NewGuid().ToString('N').Substring(0, 6).ToUpperInvariant()
$facilityName = "Template Facility $uniqueSuffix"
$patientName = "Template Patient $uniqueSuffix"
$rxName = "Template Capsule $uniqueSuffix"
$prescriberName = 'Dr Template Sender'
$phoneNumber = '018171700'
$curatedRecipientName = "Template Review $uniqueSuffix"
$curatedRecipientEmail = "review-$($uniqueSuffix.ToLowerInvariant())@example.invalid"

$recipientLines = @(
    'RecipientName,EmailAddress,MatchTerms,Active'
    "$curatedRecipientName,$curatedRecipientEmail,$facilityName,TRUE"
)
[System.IO.File]::WriteAllLines($recipientPath, $recipientLines, [System.Text.Encoding]::ASCII)

$configJson = @'
{
  "Printer": {
    "Name": "printRxer",
    "DriverName": "PrintRxer XPS Driver",
    "PortName": "printrx:"
  },
  "Paths": {
    "WorkingRoot": ".\\working",
    "RecipientsCsvPath": ".\\data\\recipients.csv"
  },
  "Recipients": {
    "NameColumn": "RecipientName",
    "EmailColumn": "EmailAddress",
    "MatchTermsColumn": "MatchTerms",
    "ActiveColumn": "Active",
    "AliasSeparator": ";",
    "PreferredFilePrefix": "recipients",
    "MinimumAliasLength": 4
  },
  "Mail": {
    "SendMode": "Display",
    "UnmatchedMode": "Archive",
    "RecipientOverride": "",
    "Cc": "",
    "Bcc": "",
    "SubjectTemplate": "MN-CMS - {SenderFacilitySubjectSegment}Electronically transmitted Rx",
    "BodyTemplate": "Hi,\r\n\r\nPlease see the attached electronically transmitted prescription.\r\n{PatientNameLine}{SenderNameLine}{SenderFacilityLine}{SenderPhoneLine}\r\n{UserMessageBlock}Kind regards,\r\nMN-CMS",
    "AttachmentNameTemplate": "Rx-{GeneratedAtFile}-{SenderFileLabel}.pdf",
    "CustomMessage": "",
    "SendUsingAccountSmtp": ""
  },
  "Rendering": {
    "Dpi": 96,
    "JpegQuality": 75
  },
  "Processing": {
    "PollIntervalSeconds": 1,
    "ArchiveRetentionDays": 0,
    "MinimumFreeDiskBytes": 1048576
  },
  "Logging": {
    "VerboseConsole": true
  }
}
'@
[System.IO.File]::WriteAllText($configPath, $configJson.TrimStart(), [System.Text.Encoding]::ASCII)

$configObject = $configJson | ConvertFrom-Json
$subjectTemplate = [string]$configObject.Mail.SubjectTemplate
if ($subjectTemplate -notmatch 'SenderFacilitySubjectSegment') {
    throw 'Mail-template policy test expected the subject to include the extracted facility segment.'
}
if ($subjectTemplate -match 'RxNameSubject|Medication') {
    throw 'Mail-template policy test expected the subject to avoid medication/Rx name tokens.'
}

& (Join-Path $PSScriptRoot 'Build-PrintRxerAgent.ps1') -OutputPath $BuildOutputPath
if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $BuildOutputPath)) {
    throw 'Managed agent build failed during manual-picker policy test.'
}

& $BuildOutputPath generate-sample --config $configPath `
    --line "Practice: $facilityName" `
    --line "Attn: $facilityName" `
    --line "Patient: $patientName" `
    --line "Medication: $rxName" `
    --line "Prescriber: $prescriberName" `
    --line "Phone: $phoneNumber"
if ($LASTEXITCODE -ne 0) {
    throw 'generate-sample failed during manual-picker policy test.'
}

& $BuildOutputPath process-once --config $configPath
if ($LASTEXITCODE -ne 0) {
    throw 'process-once failed during manual-picker policy test.'
}

$unmatchedDirectories = @(Get-ChildItem -LiteralPath (Join-Path $workingRoot 'archive\unmatched') -Directory -ErrorAction Stop)
if ($unmatchedDirectories.Count -ne 1) {
    throw "Expected exactly one unmatched archive directory, found $($unmatchedDirectories.Count)."
}

$draftRoot = Join-Path $workingRoot 'archive\drafts'
$draftDirectories = @(Get-ChildItem -LiteralPath $draftRoot -Directory -ErrorAction SilentlyContinue)
if ($draftDirectories.Count -ne 0) {
    throw "Expected no Outlook draft archives without a picker selection, found $($draftDirectories.Count)."
}

$metadataPath = Join-Path $unmatchedDirectories[0].FullName 'metadata.json'
if (-not (Test-Path -LiteralPath $metadataPath)) {
    throw "Expected metadata.json inside $($unmatchedDirectories[0].FullName)."
}

$unexpectedFiles = @(
    Get-ChildItem -LiteralPath $unmatchedDirectories[0].FullName -Recurse -File -ErrorAction Stop |
        Where-Object { $_.Name -ne 'metadata.json' }
)
if ($unexpectedFiles.Count -ne 0) {
    $unexpectedNames = ($unexpectedFiles | Select-Object -ExpandProperty Name) -join ', '
    throw "Expected metadata-only unmatched archive, found extra files: $unexpectedNames."
}

$metadata = Get-Content -LiteralPath $metadataPath -Raw | ConvertFrom-Json
$actualRecipient = if ($metadata.PSObject.Properties['ActualRecipient']) { [string]$metadata.ActualRecipient } else { '' }
$entryId = if ($metadata.PSObject.Properties['EntryId']) { [string]$metadata.EntryId } else { '' }
$checks = [ordered]@{
    PickerRequired = [string]$metadata.Status -eq 'PickerRequired'
    SelectionWindowRequired = [bool]$metadata.SelectionWindowRequired
    NoLegacyRecipientStatus = $metadata.PSObject.Properties['AutoMatchStatus'] -eq $null
    NoLegacyRecipientEmail = $metadata.PSObject.Properties['AutoMatchedEmail'] -eq $null
    NoActualRecipientWithoutSelection = [string]::IsNullOrWhiteSpace($actualRecipient)
    NoOutlookEntryWithoutSelection = [string]::IsNullOrWhiteSpace($entryId)
    BackgroundAttachmentPreparation = [string]$metadata.AttachmentPreparation -eq 'Background'
    AttachmentPreparationCompleted = $metadata.PSObject.Properties['AttachmentPreparationCompletedAt'] -ne $null
    MetadataOnlyArchive = [string]$metadata.ArchiveContents -eq 'MetadataOnly'
    PayloadNotRetained = -not [bool]$metadata.PayloadRetained
}

$failedChecks = @($checks.GetEnumerator() | Where-Object { -not $_.Value })
if ($failedChecks.Count -gt 0) {
    $failedNames = ($failedChecks | ForEach-Object { $_.Key }) -join ', '
    throw "Manual-picker policy verification failed: $failedNames"
}

$reportLines = @(
    "Manual picker policy build: $BuildOutputPath"
    "Unmatched archive fixture: $($unmatchedDirectories[0].FullName)"
    "Archive status: $($metadata.Status)"
    "Checks: $((($checks.GetEnumerator() | ForEach-Object { '{0}={1}' -f $_.Key, $_.Value }) -join '; '))"
)
[System.IO.File]::WriteAllLines($reportPath, $reportLines, [System.Text.Encoding]::ASCII)

Write-Host "Manual picker policy build: $BuildOutputPath"
Write-Host "Unmatched archive fixture: $($unmatchedDirectories[0].FullName)"
Write-Host "Manual picker policy report: $reportPath"
