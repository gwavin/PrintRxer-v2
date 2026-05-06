[CmdletBinding()]
param(
    [string]$ConfigPath,
    [string]$RecipientSource,
    [string]$ReportPath,
    [int]$MaxAgeDays = 30,
    [switch]$IncludeRowDiagnostics
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path $repoRoot 'config\printrxer.settings.json'
}
if ([string]::IsNullOrWhiteSpace($ReportPath)) {
    $reportDirectory = Join-Path $repoRoot 'bin\logs'
    $ReportPath = Join-Path $reportDirectory ("PrintRxerRecipientGovernance-report-{0}.json" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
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

function Get-OptionalPropertyValue {
    param(
        [object]$Object,
        [string]$Name
    )

    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property) {
        return $null
    }

    return $property.Value
}

function Test-ActiveValue {
    param([object]$Value)

    if ($null -eq $Value) {
        return $true
    }

    $text = ([string]$Value).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) {
        return $true
    }

    return -not (@('0', 'false', 'no', 'n', 'inactive', 'disabled', 'exclude') -contains $text.ToLowerInvariant())
}

function Split-Aliases {
    param(
        [object]$Value,
        [string]$Separator
    )

    if ($null -eq $Value -or [string]::IsNullOrWhiteSpace([string]$Value)) {
        return @()
    }

    $escaped = [regex]::Escape($Separator)
    return @(([string]$Value -split $escaped) | ForEach-Object { $_.Trim() } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
}

function Get-StringSha256 {
    param([string]$Value)

    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($Value)
        return ([BitConverter]::ToString($sha256.ComputeHash($bytes)) -replace '-', '').ToLowerInvariant()
    } finally {
        $sha256.Dispose()
    }
}

function Convert-ColumnLettersToIndex {
    param([string]$Letters)

    $value = 0
    foreach ($character in $Letters.ToUpperInvariant().ToCharArray()) {
        if ($character -lt 'A' -or $character -gt 'Z') {
            continue
        }

        $value = ($value * 26) + ([int][char]$character - [int][char]'A' + 1)
    }

    return $value - 1
}

function Get-XlsxSharedStrings {
    param([System.IO.Compression.ZipArchive]$Zip)

    $entry = $Zip.GetEntry('xl/sharedStrings.xml')
    if ($null -eq $entry) {
        return @()
    }

    $document = New-Object System.Xml.XmlDocument
    $stream = $entry.Open()
    try {
        $document.Load($stream)
    } finally {
        $stream.Dispose()
    }

    $namespaceManager = New-Object System.Xml.XmlNamespaceManager($document.NameTable)
    $namespaceManager.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
    return @($document.SelectNodes('//x:si', $namespaceManager) | ForEach-Object {
        ($_.SelectNodes('.//x:t', $namespaceManager) | ForEach-Object { $_.InnerText }) -join ''
    })
}

function Import-XlsxFirstWorksheet {
    param([string]$Path)

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $sharedStrings = Get-XlsxSharedStrings -Zip $zip
        $sheetEntry = $zip.GetEntry('xl/worksheets/sheet1.xml')
        if ($null -eq $sheetEntry) {
            throw 'The workbook does not contain xl/worksheets/sheet1.xml.'
        }

        $document = New-Object System.Xml.XmlDocument
        $stream = $sheetEntry.Open()
        try {
            $document.Load($stream)
        } finally {
            $stream.Dispose()
        }

        $namespaceManager = New-Object System.Xml.XmlNamespaceManager($document.NameTable)
        $namespaceManager.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        $rows = @()
        foreach ($rowNode in $document.SelectNodes('//x:sheetData/x:row', $namespaceManager)) {
            $values = @{}
            foreach ($cellNode in $rowNode.SelectNodes('x:c', $namespaceManager)) {
                $reference = $cellNode.GetAttribute('r')
                if ($reference -notmatch '^([A-Z]+)') {
                    continue
                }

                $columnIndex = Convert-ColumnLettersToIndex -Letters $Matches[1]
                $type = $cellNode.GetAttribute('t')
                $rawValueNode = $cellNode.SelectSingleNode('x:v', $namespaceManager)
                $inlineValueNode = $cellNode.SelectSingleNode('x:is/x:t', $namespaceManager)
                $value = ''
                if ($rawValueNode) {
                    $raw = $rawValueNode.InnerText
                    if ($type -eq 's') {
                        $sharedIndex = 0
                        if ([int]::TryParse($raw, [ref]$sharedIndex) -and $sharedIndex -ge 0 -and $sharedIndex -lt $sharedStrings.Count) {
                            $value = $sharedStrings[$sharedIndex]
                        }
                    } else {
                        $value = $raw
                    }
                } elseif ($inlineValueNode) {
                    $value = $inlineValueNode.InnerText
                }

                $values[$columnIndex] = $value
            }

            $rows += ,$values
        }

        if ($rows.Count -eq 0) {
            return @()
        }

        $headerMap = @{}
        foreach ($entry in $rows[0].GetEnumerator()) {
            $header = ([string]$entry.Value).Trim()
            if (-not [string]::IsNullOrWhiteSpace($header)) {
                $headerMap[[int]$entry.Key] = $header
            }
        }

        $objects = New-Object System.Collections.Generic.List[object]
        foreach ($row in $rows | Select-Object -Skip 1) {
            $object = [ordered]@{}
            foreach ($headerEntry in $headerMap.GetEnumerator()) {
                $object[$headerEntry.Value] = if ($row.ContainsKey($headerEntry.Key)) { $row[$headerEntry.Key] } else { '' }
            }
            $objects.Add([pscustomobject]$object) | Out-Null
        }

        return @($objects.ToArray())
    } finally {
        $zip.Dispose()
    }
}

function Import-RecipientRows {
    param([string]$Path)

    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($extension -eq '.csv') {
        return @(Import-Csv -LiteralPath $Path)
    }
    if ($extension -eq '.xlsx') {
        return @(Import-XlsxFirstWorksheet -Path $Path)
    }

    throw "Unsupported recipient source extension: $extension"
}

function Resolve-ColumnName {
    param(
        [string[]]$AvailableColumns,
        [string]$ConfiguredColumn,
        [string[]]$FallbackColumns
    )

    if (-not [string]::IsNullOrWhiteSpace($ConfiguredColumn)) {
        $match = $AvailableColumns | Where-Object { [string]::Equals($_, $ConfiguredColumn, [System.StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1
        if ($match) {
            return [string]$match
        }
    }

    foreach ($fallback in $FallbackColumns) {
        $match = $AvailableColumns | Where-Object { [string]::Equals($_, $fallback, [System.StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1
        if ($match) {
            return [string]$match
        }
    }

    return ''
}

$config = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
$configDirectory = Split-Path -Parent $ConfigPath
$configuredRecipientPath = Resolve-ConfiguredPath -Path ([string]$config.Paths.RecipientsCsvPath) -BaseDirectory $configDirectory
$preferredPrefix = [string]$config.Recipients.PreferredFilePrefix

if ([string]::IsNullOrWhiteSpace($RecipientSource)) {
    if ([System.IO.Path]::GetExtension($configuredRecipientPath)) {
        $RecipientSource = $configuredRecipientPath
    } else {
        $candidateFiles = @(Get-ChildItem -LiteralPath $configuredRecipientPath -File -ErrorAction SilentlyContinue | Where-Object {
            @('.csv', '.xlsx', '.xlsm') -contains $_.Extension.ToLowerInvariant()
        } | Sort-Object @{ Expression = { $_.Name.StartsWith($preferredPrefix, [System.StringComparison]::OrdinalIgnoreCase) }; Descending = $true }, LastWriteTimeUtc -Descending)
        if ($candidateFiles.Count -gt 0) {
            $RecipientSource = $candidateFiles[0].FullName
        }
    }
}

if ([string]::IsNullOrWhiteSpace($RecipientSource) -or -not (Test-Path -LiteralPath $RecipientSource)) {
    throw "Recipient source not found. Configured path: $configuredRecipientPath"
}

$recipientItem = Get-Item -LiteralPath $RecipientSource
$rows = @(Import-RecipientRows -Path $recipientItem.FullName)
$nameColumn = [string]$config.Recipients.NameColumn
$emailColumn = [string]$config.Recipients.EmailColumn
$aliasColumn = [string]$config.Recipients.MatchTermsColumn
$activeColumn = [string]$config.Recipients.ActiveColumn
$aliasSeparator = if ([string]::IsNullOrWhiteSpace([string]$config.Recipients.AliasSeparator)) { ';' } else { [string]$config.Recipients.AliasSeparator }
$availableColumns = if ($rows.Count -gt 0) { @($rows[0].PSObject.Properties | Select-Object -ExpandProperty Name) } else { @() }
$effectiveNameColumn = Resolve-ColumnName -AvailableColumns $availableColumns -ConfiguredColumn $nameColumn -FallbackColumns @('Display Name', 'Name', 'RecipientName')
$effectiveEmailColumn = Resolve-ColumnName -AvailableColumns $availableColumns -ConfiguredColumn $emailColumn -FallbackColumns @('Healthmail Email', 'E-mail Address', 'Email', 'EmailAddress')
$effectiveAliasColumn = Resolve-ColumnName -AvailableColumns $availableColumns -ConfiguredColumn $aliasColumn -FallbackColumns @('MatchTerms', 'Aliases', 'Alias')
$effectiveActiveColumn = Resolve-ColumnName -AvailableColumns $availableColumns -ConfiguredColumn $activeColumn -FallbackColumns @('Active', 'Enabled')

$emailRegex = '^[^@\s]+@[^@\s]+\.[^@\s]+$'
$activeRows = New-Object System.Collections.Generic.List[object]
$inactiveRows = New-Object System.Collections.Generic.List[object]
$diagnostics = New-Object System.Collections.Generic.List[object]
$emailCounts = @{}
$nameCounts = @{}
$aliasCounts = @{}
$invalidEmailCount = 0
$missingEmailCount = 0

for ($index = 0; $index -lt $rows.Count; $index++) {
    $row = $rows[$index]
    $displayRowNumber = $index + 2
    $name = [string](Get-OptionalPropertyValue -Object $row -Name $effectiveNameColumn)
    $email = ([string](Get-OptionalPropertyValue -Object $row -Name $effectiveEmailColumn)).Trim()
    $activeValue = if ([string]::IsNullOrWhiteSpace($effectiveActiveColumn)) { $null } else { Get-OptionalPropertyValue -Object $row -Name $effectiveActiveColumn }
    $isActive = Test-ActiveValue -Value $activeValue
    $aliases = if ([string]::IsNullOrWhiteSpace($effectiveAliasColumn)) { @() } else { Split-Aliases -Value (Get-OptionalPropertyValue -Object $row -Name $effectiveAliasColumn) -Separator $aliasSeparator }

    if ($isActive) {
        $activeRows.Add($row) | Out-Null
        if ([string]::IsNullOrWhiteSpace($email)) {
            $missingEmailCount++
            if ($IncludeRowDiagnostics) {
                $diagnostics.Add([pscustomobject]@{ RowNumber = $displayRowNumber; Severity = 'Error'; Code = 'MissingEmail'; Name = $name }) | Out-Null
            }
        } elseif ($email -notmatch $emailRegex) {
            $invalidEmailCount++
            if ($IncludeRowDiagnostics) {
                $diagnostics.Add([pscustomobject]@{ RowNumber = $displayRowNumber; Severity = 'Error'; Code = 'InvalidEmail'; Name = $name; EmailHash = Get-StringSha256 -Value $email }) | Out-Null
            }
        } else {
            $key = $email.ToLowerInvariant()
            $emailCounts[$key] = 1 + [int]($emailCounts[$key])
        }

        if (-not [string]::IsNullOrWhiteSpace($name)) {
            $nameKey = $name.Trim().ToLowerInvariant()
            $nameCounts[$nameKey] = 1 + [int]($nameCounts[$nameKey])
        }
        foreach ($alias in $aliases) {
            $aliasKey = $alias.ToLowerInvariant()
            $aliasCounts[$aliasKey] = 1 + [int]($aliasCounts[$aliasKey])
        }
    } else {
        $inactiveRows.Add($row) | Out-Null
    }
}

$duplicateEmailCount = @($emailCounts.GetEnumerator() | Where-Object { $_.Value -gt 1 }).Count
$duplicateNameCount = @($nameCounts.GetEnumerator() | Where-Object { $_.Value -gt 1 }).Count
$duplicateAliasCount = @($aliasCounts.GetEnumerator() | Where-Object { $_.Value -gt 1 }).Count
$ageDays = [Math]::Round(((Get-Date) - $recipientItem.LastWriteTime).TotalDays, 2)
$hash = Get-FileHash -LiteralPath $recipientItem.FullName -Algorithm SHA256

$issues = New-Object System.Collections.Generic.List[object]
foreach ($mapping in @(
    @{ Label = 'NameColumn'; Configured = $nameColumn; Effective = $effectiveNameColumn },
    @{ Label = 'EmailColumn'; Configured = $emailColumn; Effective = $effectiveEmailColumn },
    @{ Label = 'MatchTermsColumn'; Configured = $aliasColumn; Effective = $effectiveAliasColumn },
    @{ Label = 'ActiveColumn'; Configured = $activeColumn; Effective = $effectiveActiveColumn }
)) {
    if (-not [string]::IsNullOrWhiteSpace($mapping.Configured) -and
        -not ($availableColumns | Where-Object { [string]::Equals($_, $mapping.Configured, [System.StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1)) {
        $issues.Add([pscustomobject]@{
            Severity = 'Warning'
            Code = 'ConfiguredColumnMissing'
            Message = ("Configured {0} '{1}' was not found. Effective column used for this report: '{2}'." -f $mapping.Label, $mapping.Configured, $mapping.Effective)
        }) | Out-Null
    }
}
if (-not $recipientItem.Name.StartsWith($preferredPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
    $issues.Add([pscustomobject]@{ Severity = 'Warning'; Code = 'PreferredPrefixMismatch'; Message = "Recipient filename does not start with preferred prefix '$preferredPrefix'." }) | Out-Null
}
if ($ageDays -gt $MaxAgeDays) {
    $issues.Add([pscustomobject]@{ Severity = 'Warning'; Code = 'StaleRecipientSource'; Message = "Recipient source is $ageDays days old; threshold is $MaxAgeDays days." }) | Out-Null
}
if ($invalidEmailCount -gt 0 -or $missingEmailCount -gt 0) {
    $issues.Add([pscustomobject]@{ Severity = 'Error'; Code = 'EmailQuality'; Message = "Active rows include $invalidEmailCount invalid and $missingEmailCount missing email values." }) | Out-Null
}
if ($duplicateEmailCount -gt 0 -or $duplicateNameCount -gt 0 -or $duplicateAliasCount -gt 0) {
    $issues.Add([pscustomobject]@{ Severity = 'Warning'; Code = 'Duplicates'; Message = "Duplicate groups: email=$duplicateEmailCount, name=$duplicateNameCount, alias=$duplicateAliasCount." }) | Out-Null
}

$report = [pscustomobject]@{
    Tool = 'New-PrintRxerRecipientGovernanceReport'
    GeneratedAt = (Get-Date).ToString('o')
    ConfigPath = $ConfigPath
    RecipientSource = [pscustomobject]@{
        Path = $recipientItem.FullName
        FileName = $recipientItem.Name
        Extension = $recipientItem.Extension
        SizeBytes = [int64]$recipientItem.Length
        LastWriteTimeUtc = $recipientItem.LastWriteTimeUtc.ToString('o')
        AgeDays = $ageDays
        SHA256 = $hash.Hash.ToLowerInvariant()
        PreferredPrefix = $preferredPrefix
        PreferredPrefixMatches = $recipientItem.Name.StartsWith($preferredPrefix, [System.StringComparison]::OrdinalIgnoreCase)
    }
    ColumnMapping = [pscustomobject]@{
        NameColumn = $nameColumn
        EmailColumn = $emailColumn
        MatchTermsColumn = $aliasColumn
        ActiveColumn = $activeColumn
        AliasSeparator = $aliasSeparator
        AvailableColumns = @($availableColumns)
        EffectiveNameColumn = $effectiveNameColumn
        EffectiveEmailColumn = $effectiveEmailColumn
        EffectiveMatchTermsColumn = $effectiveAliasColumn
        EffectiveActiveColumn = $effectiveActiveColumn
    }
    Summary = [pscustomobject]@{
        TotalRows = $rows.Count
        ActiveRows = $activeRows.Count
        InactiveRows = $inactiveRows.Count
        MissingEmailRows = $missingEmailCount
        InvalidEmailRows = $invalidEmailCount
        DuplicateEmailGroups = $duplicateEmailCount
        DuplicateNameGroups = $duplicateNameCount
        DuplicateAliasGroups = $duplicateAliasCount
        MaxAgeDays = $MaxAgeDays
        WithinFreshnessThreshold = $ageDays -le $MaxAgeDays
    }
    Issues = @($issues.ToArray())
    RowDiagnosticsIncluded = [bool]$IncludeRowDiagnostics
    RowDiagnostics = if ($IncludeRowDiagnostics) { @($diagnostics.ToArray()) } else { @() }
    Excluded = @(
        'Full recipient rows are not included by default.',
        'Email addresses are not listed in duplicate groups by default.',
        'Use the source workbook/CSV locally for correction work.'
    )
}

$parent = Split-Path -Parent $ReportPath
if (-not [string]::IsNullOrWhiteSpace($parent)) {
    New-Item -ItemType Directory -Path $parent -Force | Out-Null
}
$report | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $ReportPath -Encoding UTF8

Write-Host "Recipient governance report: $ReportPath"
Write-Host ("Rows: total={0}, active={1}, inactive={2}" -f $rows.Count, $activeRows.Count, $inactiveRows.Count)
Write-Host ("Issues: {0}" -f $issues.Count)

if (@($issues | Where-Object { $_.Severity -eq 'Error' }).Count -gt 0) {
    exit 1
}
