[CmdletBinding()]
param(
    [string]$OutputRoot,
    [string]$BuildOutputPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes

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

function Assert-MetadataOnlyArchive {
    param(
        [string]$ArchivePath
    )

    $metadataPath = Join-Path $ArchivePath 'metadata.json'
    if (-not (Test-Path -LiteralPath $metadataPath)) {
        throw "Expected metadata.json inside $ArchivePath."
    }

    $unexpectedFiles = @(
        Get-ChildItem -LiteralPath $ArchivePath -Recurse -File -ErrorAction Stop |
            Where-Object { $_.Name -ne 'metadata.json' }
    )
    if ($unexpectedFiles.Count -ne 0) {
        $unexpectedNames = ($unexpectedFiles | Select-Object -ExpandProperty Name) -join ', '
        throw "Expected metadata-only archive at $ArchivePath, found extra files: $unexpectedNames."
    }
}

if (-not ('PrintRxerTestWin32' -as [type])) {
    Add-Type @'
using System;
using System.Runtime.InteropServices;

public static class PrintRxerTestWin32
{
    private const uint MONITOR_DEFAULTTONEAREST = 2;
    private const int GWL_EXSTYLE = -20;
    private const long WS_EX_TOPMOST = 0x00000008L;

    [StructLayout(LayoutKind.Sequential)]
    public struct RECT
    {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Auto)]
    public struct MONITORINFO
    {
        public int cbSize;
        public RECT rcMonitor;
        public RECT rcWork;
        public int dwFlags;
    }

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static extern bool IsWindowVisible(IntPtr hWnd);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);

    [DllImport("user32.dll")]
    public static extern IntPtr MonitorFromWindow(IntPtr hWnd, uint dwFlags);

    [DllImport("user32.dll", CharSet = CharSet.Auto)]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static extern bool GetMonitorInfo(IntPtr hMonitor, ref MONITORINFO lpmi);

    [DllImport("user32.dll", EntryPoint = "GetWindowLongPtrW", SetLastError = true)]
    private static extern IntPtr GetWindowLongPtr64(IntPtr hWnd, int nIndex);

    [DllImport("user32.dll", EntryPoint = "GetWindowLongW", SetLastError = true)]
    private static extern IntPtr GetWindowLongPtr32(IntPtr hWnd, int nIndex);

    public static bool IsWindowTopMost(IntPtr hWnd)
    {
        IntPtr style = IntPtr.Size == 8
            ? GetWindowLongPtr64(hWnd, GWL_EXSTYLE)
            : GetWindowLongPtr32(hWnd, GWL_EXSTYLE);
        return ((long)style & WS_EX_TOPMOST) != 0;
    }

    public static bool TryGetWindowWorkArea(IntPtr hWnd, out RECT rect)
    {
        rect = new RECT();
        IntPtr monitor = MonitorFromWindow(hWnd, MONITOR_DEFAULTTONEAREST);
        if (monitor == IntPtr.Zero)
        {
            return false;
        }

        MONITORINFO monitorInfo = new MONITORINFO();
        monitorInfo.cbSize = Marshal.SizeOf(typeof(MONITORINFO));
        if (!GetMonitorInfo(monitor, ref monitorInfo))
        {
            return false;
        }

        rect = monitorInfo.rcWork;
        return true;
    }
}
'@
}

function Assert-WindowVisibleOnPrimaryScreen {
    param(
        [System.Diagnostics.Process]$Process
    )

    $pickerEdgePadding = 16
    $preferredScreenFraction = 0.75

    if ($null -eq $Process) {
        throw 'Expected a running watch-mode process.'
    }

    $deadlineUtc = [DateTime]::UtcNow.AddSeconds(2)
    do {
        Start-Sleep -Milliseconds 100
        $Process.Refresh()
        if ($Process.MainWindowHandle -ne [IntPtr]::Zero) {
            break
        }
    } while (-not $Process.HasExited -and [DateTime]::UtcNow -lt $deadlineUtc)

    if ($Process.MainWindowHandle -eq [IntPtr]::Zero) {
        throw 'Expected the watch-mode process to expose a picker window handle.'
    }

    if (-not [PrintRxerTestWin32]::IsWindowVisible($Process.MainWindowHandle)) {
        throw 'Expected the picker window to be visible.'
    }

    $rect = New-Object PrintRxerTestWin32+RECT
    if (-not [PrintRxerTestWin32]::GetWindowRect($Process.MainWindowHandle, [ref]$rect)) {
        throw 'Expected GetWindowRect to succeed for the picker window.'
    }

    $windowLeft = $rect.Left
    $windowTop = $rect.Top
    $windowRight = $rect.Right
    $windowBottom = $rect.Bottom
    $workAreaRect = New-Object PrintRxerTestWin32+RECT
    if (-not [PrintRxerTestWin32]::TryGetWindowWorkArea($Process.MainWindowHandle, [ref]$workAreaRect)) {
        throw 'Expected to resolve the picker work area from Win32 monitor information.'
    }

    $workArea = [pscustomobject]@{
        Left = $workAreaRect.Left
        Top = $workAreaRect.Top
        Right = $workAreaRect.Right
        Bottom = $workAreaRect.Bottom
        Width = $workAreaRect.Right - $workAreaRect.Left
        Height = $workAreaRect.Bottom - $workAreaRect.Top
    }
    $intersectsPrimaryScreen =
        $windowRight -gt $workArea.Left -and
        $windowLeft -lt $workArea.Right -and
        $windowBottom -gt $workArea.Top -and
        $windowTop -lt $workArea.Bottom

    if (-not $intersectsPrimaryScreen) {
        throw "Expected the picker window to intersect the primary screen. Bounds: [$windowLeft,$windowTop,$windowRight,$windowBottom]. Primary work area: [$($workArea.Left),$($workArea.Top),$($workArea.Right),$($workArea.Bottom)]."
    }

    $windowCenterY = ($windowTop + $windowBottom) / 2.0
    $primaryCenterY = $workArea.Top + ($workArea.Height / 2.0)
    $verticalDrift = [Math]::Abs($windowCenterY - $primaryCenterY)
    if ($verticalDrift -gt 96) {
        throw "Expected the picker window to stay vertically centered on the primary screen. Bounds: [$windowLeft,$windowTop,$windowRight,$windowBottom]. Primary work area: [$($workArea.Left),$($workArea.Top),$($workArea.Right),$($workArea.Bottom)]."
    }

    $windowWidth = $windowRight - $windowLeft
    $maximumLeft = $workArea.Right - $windowWidth
    $expectedLeft = $workArea.Left + [Math]::Max(0, [Math]::Min($pickerEdgePadding, [Math]::Max(0, $maximumLeft - $workArea.Left)))
    $horizontalDrift = [Math]::Abs($windowLeft - $expectedLeft)
    if ($horizontalDrift -gt 24) {
        throw "Expected the picker window to stay left-aligned on the primary screen. Bounds: [$windowLeft,$windowTop,$windowRight,$windowBottom]. Expected left near $expectedLeft. Primary work area: [$($workArea.Left),$($workArea.Top),$($workArea.Right),$($workArea.Bottom)]."
    }

    $preferredRightBoundary = $workArea.Left + [Math]::Floor($workArea.Width * $preferredScreenFraction)
    $preferredZoneWidth = $preferredRightBoundary - $expectedLeft
    $minimumWidth = [Math]::Min(920, $workArea.Width)
    if ($preferredZoneWidth -ge $minimumWidth -and $windowRight -gt ($preferredRightBoundary + 24)) {
        throw "Expected the picker window to remain inside the left 75% of the primary screen when space allows. Bounds: [$windowLeft,$windowTop,$windowRight,$windowBottom]. Preferred boundary: $preferredRightBoundary."
    }
}

function Assert-RecipientListShowsExpandablePreview {
    param(
        [System.Diagnostics.Process]$Process
    )

    if ($null -eq $Process) {
        throw 'Expected a running watch-mode process.'
    }

    $windowElement = [System.Windows.Automation.AutomationElement]::FromHandle($Process.MainWindowHandle)
    if ($null -eq $windowElement) {
        throw 'Expected to resolve the picker AutomationElement from the window handle.'
    }

    $listControlTypes = @(
        [System.Windows.Automation.ControlType]::DataGrid,
        [System.Windows.Automation.ControlType]::List
    )
    $listElement = $null
    foreach ($listControlType in $listControlTypes) {
        $listCondition = New-Object System.Windows.Automation.PropertyCondition(
            [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
            $listControlType)
        $listElement = $windowElement.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $listCondition)
        if ($null -ne $listElement) {
            break
        }
    }
    if ($null -eq $listElement) {
        throw 'Expected to find the recipient list in the picker window.'
    }

    $itemControlTypes = @(
        [System.Windows.Automation.ControlType]::DataItem,
        [System.Windows.Automation.ControlType]::ListItem
    )
    $firstItem = $null
    foreach ($itemControlType in $itemControlTypes) {
        $itemCondition = New-Object System.Windows.Automation.PropertyCondition(
            [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
            $itemControlType)
        $firstItem = $listElement.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $itemCondition)
        if ($null -ne $firstItem) {
            break
        }
    }
    if ($null -eq $firstItem) {
        throw 'Expected the recipient list to contain at least one visible row.'
    }

    $listBounds = $listElement.Current.BoundingRectangle
    $itemBounds = $firstItem.Current.BoundingRectangle
    if ($listBounds.Height -le 0 -or $itemBounds.Height -le 0) {
        throw 'Expected the recipient list and its first row to expose measurable bounds.'
    }

    $heightRatio = $listBounds.Height / $itemBounds.Height
    if ($heightRatio -lt 5.1 -or $heightRatio -gt 6.1) {
        throw "Expected the recipient list to open at roughly 4.5 visible rows plus header chrome, but the measured ratio was $([Math]::Round($heightRatio, 2)). List height: $([Math]::Round($listBounds.Height, 2)); row height: $([Math]::Round($itemBounds.Height, 2))."
    }
}

function Assert-PickerSearchFieldHasKeyboardFocus {
    param(
        [System.Diagnostics.Process]$Process
    )

    if ($null -eq $Process) {
        throw 'Expected a running watch-mode process.'
    }

    $focusedElement = [System.Windows.Automation.AutomationElement]::FocusedElement
    if ($null -eq $focusedElement) {
        throw 'Expected a focused UI Automation element while the picker is open.'
    }

    if ($focusedElement.Current.ControlType -ne [System.Windows.Automation.ControlType]::Edit) {
        throw "Expected keyboard focus to be in the picker search field, but focused control type was $($focusedElement.Current.ControlType.ProgrammaticName)."
    }

    if ([string]$focusedElement.Current.Name -ne 'Recipient search') {
        throw "Expected keyboard focus to be in the picker recipient search field, but focused edit field was '$($focusedElement.Current.Name)'."
    }

    $windowElement = [System.Windows.Automation.AutomationElement]::FromHandle($Process.MainWindowHandle)
    if ($null -eq $windowElement) {
        throw 'Expected to resolve the picker AutomationElement from the window handle.'
    }

    $treeWalker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
    $ancestor = $focusedElement
    while ($null -ne $ancestor) {
        if ($ancestor -eq $windowElement) {
            return
        }

        $ancestor = $treeWalker.GetParent($ancestor)
    }

    throw 'Expected keyboard focus to be inside the picker window.'
}

function Assert-PickerWindowTopMost {
    param(
        [System.Diagnostics.Process]$Process
    )

    if ($null -eq $Process) {
        throw 'Expected a running watch-mode process.'
    }

    if ($Process.MainWindowHandle -eq [IntPtr]::Zero) {
        throw 'Expected the watch-mode process to expose a picker window handle.'
    }

    if (-not [PrintRxerTestWin32]::IsWindowTopMost($Process.MainWindowHandle)) {
        throw 'Expected the preparing picker window to stay topmost while the final XPS payload is still pending.'
    }
}

function Assert-NoVisiblePickerWindow {
    param(
        [System.Diagnostics.Process]$Process
    )

    if ($null -eq $Process) {
        throw 'Expected a running watch-mode process.'
    }

    $Process.Refresh()
    if ($Process.MainWindowHandle -eq [IntPtr]::Zero) {
        return
    }

    if ([PrintRxerTestWin32]::IsWindowVisible($Process.MainWindowHandle)) {
        throw 'Expected the picker window to close when its fixed open timer expires, even while the final XPS payload is still pending.'
    }
}

function Assert-PreparingPickerShowsProgress {
    param(
        [System.Diagnostics.Process]$Process
    )

    if ($null -eq $Process) {
        throw 'Expected a running watch-mode process.'
    }

    $windowElement = [System.Windows.Automation.AutomationElement]::FromHandle($Process.MainWindowHandle)
    if ($null -eq $windowElement) {
        throw 'Expected to resolve the picker AutomationElement from the window handle.'
    }

    $progressCondition = New-Object System.Windows.Automation.PropertyCondition(
        [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
        [System.Windows.Automation.ControlType]::ProgressBar)
    $progressElement = $windowElement.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $progressCondition)
    if ($null -eq $progressElement) {
        throw 'Expected the preparing picker to show a progress bar while the final XPS payload is still pending.'
    }

    $messageNameCondition = New-Object System.Windows.Automation.PropertyCondition(
        [System.Windows.Automation.AutomationElement]::NameProperty,
        'Email message')
    $messageElement = $windowElement.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $messageNameCondition)
    if ($null -eq $messageElement) {
        throw 'Expected to find the picker email message field.'
    }

    $valuePattern = $messageElement.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern)
    if ($null -eq $valuePattern) {
        throw 'Expected the picker email message field to expose a value pattern.'
    }

    if (-not [string]::IsNullOrEmpty($valuePattern.Current.Value)) {
        throw "Expected the preparing picker email message field to be blank, found '$($valuePattern.Current.Value)'."
    }

    if (-not $valuePattern.Current.IsReadOnly) {
        throw 'Expected the preparing picker email message field to be read-only until document details are ready.'
    }
}

if ([string]::IsNullOrWhiteSpace($OutputRoot)) {
    $OutputRoot = Join-Path $repoRoot 'tmp\smoke-test'
}
if ([string]::IsNullOrWhiteSpace($BuildOutputPath)) {
    $BuildOutputPath = Join-Path $OutputRoot 'build\PrintRxer.Agent.smoketest.exe'
}

$OutputRoot = Resolve-FullPath -BasePath $repoRoot -Path $OutputRoot
$BuildOutputPath = Resolve-FullPath -BasePath $repoRoot -Path $BuildOutputPath

$workingRoot = Join-Path $OutputRoot 'working'
$dataRoot = Join-Path $OutputRoot 'data'
$configPath = Join-Path $OutputRoot 'config.json'
$recipientPath = Join-Path $dataRoot 'recipients.csv'
$reportPath = Join-Path $OutputRoot 'recipient-validation.txt'

Remove-Item -LiteralPath $OutputRoot -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Path $OutputRoot, $workingRoot, $dataRoot -Force | Out-Null

$uniqueSuffix = [System.Guid]::NewGuid().ToString('N').Substring(0, 6).ToLowerInvariant()
$knownEmail = "known-$uniqueSuffix@example.invalid"
$duplicateOneEmail = "dup-one-$uniqueSuffix@example.invalid"
$duplicateTwoEmail = "dup-two-$uniqueSuffix@example.invalid"

$recipientLines = @(
    'RecipientName,EmailAddress,MatchTerms,Active'
    "Known Clinic,$knownEmail,knownalias,TRUE"
    "Alias Clash One,$duplicateOneEmail,dupalias,TRUE"
    "Alias Clash Two,$duplicateTwoEmail,dupalias,TRUE"
    'Bad Email,bad-email,otheralias,TRUE'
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
    "SendMode": "SaveDraft",
    "UnmatchedMode": "Archive",
    "RecipientOverride": "",
    "Cc": "",
    "Bcc": "",
    "SubjectTemplate": "Test {GeneratedAtFile}",
    "BodyTemplate": "Body",
    "AttachmentNameTemplate": "Rx-{GeneratedAtFile}.pdf",
    "CustomMessage": "",
    "SendUsingAccountSmtp": ""
  },
  "Rendering": {
    "Dpi": 96,
    "JpegQuality": 75
  },
  "Processing": {
    "PollIntervalSeconds": 1,
    "PickerInactivityTimeoutSeconds": 2,
    "ArchiveRetentionDays": 0,
    "MinimumFreeDiskBytes": 1048576
  },
  "Logging": {
    "VerboseConsole": true
  }
}
'@
[System.IO.File]::WriteAllText($configPath, $configJson.TrimStart(), [System.Text.Encoding]::ASCII)

& (Join-Path $PSScriptRoot 'Build-PrintRxerAgent.ps1') -OutputPath $BuildOutputPath
if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $BuildOutputPath)) {
    throw 'Managed agent build failed during smoke test.'
}

& $BuildOutputPath generate-sample --config $configPath --line 'Prescription for unmatched token ZXQWPLM' --line 'Attn: unrelated destination'
if ($LASTEXITCODE -ne 0) {
    throw 'generate-sample failed during smoke test.'
}

$firstIncomingDirectory = Get-ChildItem -LiteralPath (Join-Path $workingRoot 'incoming') -Directory -ErrorAction Stop | Select-Object -First 1
if ($null -eq $firstIncomingDirectory) {
    throw 'Expected an incoming job after generate-sample.'
}

$firstIncomingXps = Get-ChildItem -LiteralPath $firstIncomingDirectory.FullName -Filter '*.xps' -File -ErrorAction Stop | Select-Object -First 1
if ($null -eq $firstIncomingXps) {
    throw 'Expected generated sample job to contain an XPS payload.'
}

$heldStream = [System.IO.File]::Open($firstIncomingXps.FullName, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::None)
try {
    & $BuildOutputPath process-once --config $configPath
    if ($LASTEXITCODE -ne 0) {
        throw 'process-once failed while locked XPS readiness fixture was present.'
    }

    if (-not (Test-Path -LiteralPath $firstIncomingDirectory.FullName)) {
        throw 'Expected process-once to leave a locked incoming XPS job in place until it becomes readable.'
    }
}
finally {
    $heldStream.Dispose()
}

& $BuildOutputPath process-once --config $configPath
if ($LASTEXITCODE -ne 0) {
    throw 'process-once failed during smoke test.'
}

$unmatchedDirectories = @(Get-ChildItem -LiteralPath (Join-Path $workingRoot 'archive\unmatched') -Directory -ErrorAction Stop)
if ($unmatchedDirectories.Count -ne 1) {
    throw "Expected exactly one unmatched archive directory, found $($unmatchedDirectories.Count)."
}

$archivedJobPath = $unmatchedDirectories[0].FullName
Assert-MetadataOnlyArchive -ArchivePath $archivedJobPath

$metadataPath = Join-Path $archivedJobPath 'metadata.json'
$metadata = Get-Content -LiteralPath $metadataPath -Raw | ConvertFrom-Json
if ([string]$metadata.AttachmentPreparation -ne 'Background') {
    throw "Expected background attachment preparation metadata, found '$($metadata.AttachmentPreparation)'."
}
if (-not $metadata.PSObject.Properties['AttachmentPreparationCompletedAt']) {
    throw 'Expected AttachmentPreparationCompletedAt in metadata.'
}
if ([string]$metadata.ArchiveContents -ne 'MetadataOnly') {
    throw "Expected ArchiveContents to be MetadataOnly, found '$($metadata.ArchiveContents)'."
}
if ([bool]$metadata.PayloadRetained) {
    throw 'Expected PayloadRetained to be false for unmatched archive fixture.'
}

& $BuildOutputPath generate-sample --config $configPath --line 'Recovery fixture for interrupted picker' --line 'Attn: interrupted destination'
if ($LASTEXITCODE -ne 0) {
    throw 'generate-sample failed for recovery fixture.'
}

$recoveryIncomingDirectories = @(Get-ChildItem -LiteralPath (Join-Path $workingRoot 'incoming') -Directory -ErrorAction Stop)
if ($recoveryIncomingDirectories.Count -ne 1) {
    throw "Expected one recovery fixture incoming directory, found $($recoveryIncomingDirectories.Count)."
}

$recoveryProcessingPath = Join-Path (Join-Path $workingRoot 'processing') $recoveryIncomingDirectories[0].Name
Move-Item -LiteralPath $recoveryIncomingDirectories[0].FullName -Destination $recoveryProcessingPath
[System.IO.Directory]::SetLastWriteTimeUtc($recoveryProcessingPath, [System.DateTime]::UtcNow.AddSeconds(-5))

& $BuildOutputPath process-once --config $configPath
if ($LASTEXITCODE -ne 0) {
    throw 'process-once failed for recovery fixture.'
}

$unmatchedDirectories = @(Get-ChildItem -LiteralPath (Join-Path $workingRoot 'archive\unmatched') -Directory -ErrorAction Stop)
if ($unmatchedDirectories.Count -ne 2) {
    throw "Expected two unmatched archive directories after recovery fixture, found $($unmatchedDirectories.Count)."
}

$recoveredArchive = $unmatchedDirectories | Where-Object { $_.Name -eq (Split-Path -Leaf $recoveryProcessingPath) } | Select-Object -First 1
if (-not $recoveredArchive) {
    throw 'Recovered processing fixture was not archived.'
}

Assert-MetadataOnlyArchive -ArchivePath $recoveredArchive.FullName
$recoveredMetadata = Get-Content -LiteralPath (Join-Path $recoveredArchive.FullName 'metadata.json') -Raw | ConvertFrom-Json
if (-not $recoveredMetadata.PSObject.Properties['RecoveryReviewRequired'] -or -not [bool]$recoveredMetadata.RecoveryReviewRequired) {
    throw 'Recovered processing fixture did not record RecoveryReviewRequired metadata.'
}

$timeoutConfigPath = Join-Path $OutputRoot 'config-picker-timeout.json'
$timeoutConfig = Get-Content -LiteralPath $configPath -Raw | ConvertFrom-Json
$timeoutConfig.Mail.UnmatchedMode = 'Picker'
$timeoutConfig.Processing.PickerInactivityTimeoutSeconds = 2
$timeoutConfig | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $timeoutConfigPath -Encoding ASCII

$existingUnmatchedNames = @(
    Get-ChildItem -LiteralPath (Join-Path $workingRoot 'archive\unmatched') -Directory -ErrorAction Stop |
        Select-Object -ExpandProperty Name
)

& $BuildOutputPath generate-sample --config $timeoutConfigPath --line 'Picker timeout fixture' --line 'Attn: timeout destination'
if ($LASTEXITCODE -ne 0) {
    throw 'generate-sample failed for picker timeout fixture.'
}

& $BuildOutputPath process-once --config $timeoutConfigPath
if ($LASTEXITCODE -ne 0) {
    throw 'process-once failed for picker timeout fixture.'
}

$timeoutArchives = @(
    Get-ChildItem -LiteralPath (Join-Path $workingRoot 'archive\unmatched') -Directory -ErrorAction Stop |
        Where-Object { $existingUnmatchedNames -notcontains $_.Name }
)
if ($timeoutArchives.Count -ne 1) {
    throw "Expected exactly one new unmatched archive directory after picker timeout fixture, found $($timeoutArchives.Count)."
}

Assert-MetadataOnlyArchive -ArchivePath $timeoutArchives[0].FullName
$timeoutMetadata = Get-Content -LiteralPath (Join-Path $timeoutArchives[0].FullName 'metadata.json') -Raw | ConvertFrom-Json
if ([string]$timeoutMetadata.Status -ne 'PickerTimedOut') {
    throw "Expected picker timeout fixture Status to be PickerTimedOut, found '$($timeoutMetadata.Status)'."
}
if ([string]$timeoutMetadata.SelectionWindowOutcome -ne 'TimedOut') {
    throw "Expected picker timeout fixture SelectionWindowOutcome to be TimedOut, found '$($timeoutMetadata.SelectionWindowOutcome)'."
}
if (-not $timeoutMetadata.PSObject.Properties['SelectionWindowTimedOut'] -or -not [bool]$timeoutMetadata.SelectionWindowTimedOut) {
    throw 'Expected picker timeout fixture to record SelectionWindowTimedOut.'
}
if ([int]$timeoutMetadata.SelectionWindowTimeoutSeconds -ne 2) {
    throw "Expected picker timeout fixture SelectionWindowTimeoutSeconds to be 2, found '$($timeoutMetadata.SelectionWindowTimeoutSeconds)'."
}
if (-not $timeoutMetadata.PSObject.Properties['SelectionWindowTimedOutAt']) {
    throw 'Expected picker timeout fixture to record SelectionWindowTimedOutAt.'
}
if ([string]$timeoutMetadata.PayloadDisposition -ne 'DeletedAfterAbandonment') {
    throw "Expected picker timeout fixture PayloadDisposition to be DeletedAfterAbandonment, found '$($timeoutMetadata.PayloadDisposition)'."
}

$watchProcess = $null
try {
    $watchProcess = Start-Process -FilePath $BuildOutputPath -ArgumentList @('watch', '--config', $timeoutConfigPath) -PassThru
    Start-Sleep -Seconds 1
    $secondWatchProcess = Start-Process -FilePath $BuildOutputPath -ArgumentList @('watch', '--config', $timeoutConfigPath, '--show-console') -PassThru -Wait
    if ($secondWatchProcess.ExitCode -ne 75) {
        throw "Expected duplicate watch process to exit with code 75, got $($secondWatchProcess.ExitCode)."
    }

    $existingUnmatchedNames = @(
        Get-ChildItem -LiteralPath (Join-Path $workingRoot 'archive\unmatched') -Directory -ErrorAction Stop |
            Select-Object -ExpandProperty Name
    )
    & $BuildOutputPath generate-sample --config $timeoutConfigPath --line 'Early staging picker fixture' --line 'Attn: staging destination'
    if ($LASTEXITCODE -ne 0) {
        throw 'generate-sample failed for early staging picker fixture.'
    }

    $generatedIncoming = Get-ChildItem -LiteralPath (Join-Path $workingRoot 'incoming') -Directory -ErrorAction Stop |
        Sort-Object LastWriteTime -Descending |
        Select-Object -First 1
    if ($null -eq $generatedIncoming) {
        throw 'Expected generated early staging fixture incoming directory.'
    }

    $heldIncomingRoot = Join-Path $OutputRoot 'held-incoming'
    New-Item -ItemType Directory -Path $heldIncomingRoot -Force | Out-Null
    $heldIncoming = Join-Path $heldIncomingRoot $generatedIncoming.Name
    Move-Item -LiteralPath $generatedIncoming.FullName -Destination $heldIncoming
    $stagingDirectory = Join-Path (Join-Path $workingRoot 'spool') $generatedIncoming.Name
    New-Item -ItemType Directory -Path $stagingDirectory -Force | Out-Null

    Start-Sleep -Milliseconds 750
    if ($watchProcess.HasExited) {
        throw "Expected watch-mode process to stay alive while early staging picker is open, but it exited with code $($watchProcess.ExitCode)."
    }

    Assert-WindowVisibleOnPrimaryScreen -Process $watchProcess
    Assert-PickerSearchFieldHasKeyboardFocus -Process $watchProcess
    Assert-PickerWindowTopMost -Process $watchProcess
    Assert-PreparingPickerShowsProgress -Process $watchProcess
    [System.Windows.Forms.SendKeys]::SendWait('timerinput')
    Start-Sleep -Milliseconds 1600
    Assert-NoVisiblePickerWindow -Process $watchProcess
    Move-Item -LiteralPath $heldIncoming -Destination (Join-Path $workingRoot 'incoming')
    Start-Sleep -Seconds 4

    $earlyStagingArchives = @(
        Get-ChildItem -LiteralPath (Join-Path $workingRoot 'archive\unmatched') -Directory -ErrorAction Stop |
            Where-Object { $existingUnmatchedNames -notcontains $_.Name }
    )
    if ($earlyStagingArchives.Count -ne 1) {
        throw "Expected exactly one new unmatched archive directory after early staging picker fixture, found $($earlyStagingArchives.Count)."
    }

    Assert-MetadataOnlyArchive -ArchivePath $earlyStagingArchives[0].FullName

    $existingUnmatchedNames = @(
        Get-ChildItem -LiteralPath (Join-Path $workingRoot 'archive\unmatched') -Directory -ErrorAction Stop |
            Select-Object -ExpandProperty Name
    )
    & $BuildOutputPath generate-sample --config $timeoutConfigPath --line 'Early staging timeout fixture' --line 'Attn: staging timeout destination'
    if ($LASTEXITCODE -ne 0) {
        throw 'generate-sample failed for early staging timeout fixture.'
    }

    $generatedIncoming = Get-ChildItem -LiteralPath (Join-Path $workingRoot 'incoming') -Directory -ErrorAction Stop |
        Sort-Object LastWriteTime -Descending |
        Select-Object -First 1
    if ($null -eq $generatedIncoming) {
        throw 'Expected generated early staging timeout fixture incoming directory.'
    }

    $heldIncoming = Join-Path $heldIncomingRoot $generatedIncoming.Name
    Move-Item -LiteralPath $generatedIncoming.FullName -Destination $heldIncoming
    $stagingDirectory = Join-Path (Join-Path $workingRoot 'spool') $generatedIncoming.Name
    New-Item -ItemType Directory -Path $stagingDirectory -Force | Out-Null

    Start-Sleep -Seconds 4
    Assert-NoVisiblePickerWindow -Process $watchProcess
    Move-Item -LiteralPath $heldIncoming -Destination (Join-Path $workingRoot 'incoming')
    Start-Sleep -Seconds 2

    $earlyStagingTimeoutArchives = @(
        Get-ChildItem -LiteralPath (Join-Path $workingRoot 'archive\unmatched') -Directory -ErrorAction Stop |
            Where-Object { $existingUnmatchedNames -notcontains $_.Name }
    )
    if ($earlyStagingTimeoutArchives.Count -ne 1) {
        throw "Expected exactly one new unmatched archive directory after early staging timeout fixture, found $($earlyStagingTimeoutArchives.Count)."
    }

    $earlyStagingTimeoutMetadata = Get-Content -LiteralPath (Join-Path $earlyStagingTimeoutArchives[0].FullName 'metadata.json') -Raw | ConvertFrom-Json
    if ([string]$earlyStagingTimeoutMetadata.Status -ne 'PickerTimedOut') {
        throw "Expected early staging timeout fixture Status to be PickerTimedOut, found '$($earlyStagingTimeoutMetadata.Status)'."
    }

    foreach ($fixtureIndex in 1..3) {
        $existingUnmatchedNames = @(
            Get-ChildItem -LiteralPath (Join-Path $workingRoot 'archive\unmatched') -Directory -ErrorAction Stop |
                Select-Object -ExpandProperty Name
        )

        & $BuildOutputPath generate-sample --config $timeoutConfigPath --line ("Watch mode liveness fixture " + $fixtureIndex) --line 'Attn: watch mode destination'
        if ($LASTEXITCODE -ne 0) {
            throw ("generate-sample failed for watch-mode liveness fixture " + $fixtureIndex + ".")
        }

        Start-Sleep -Seconds 1
        if ($watchProcess.HasExited) {
            throw "Expected watch-mode process to stay alive while the picker is open, but it exited with code $($watchProcess.ExitCode)."
        }
        Assert-WindowVisibleOnPrimaryScreen -Process $watchProcess
        Assert-RecipientListShowsExpandablePreview -Process $watchProcess
        Assert-PickerSearchFieldHasKeyboardFocus -Process $watchProcess

        Start-Sleep -Seconds 4
        if ($watchProcess.HasExited) {
            throw "Expected watch-mode process to remain alive after picker timeout handling, but it exited with code $($watchProcess.ExitCode)."
        }

        $watchModeArchives = @(
            Get-ChildItem -LiteralPath (Join-Path $workingRoot 'archive\unmatched') -Directory -ErrorAction Stop |
                Where-Object { $existingUnmatchedNames -notcontains $_.Name }
        )
        if ($watchModeArchives.Count -ne 1) {
            throw "Expected exactly one new unmatched archive directory after watch-mode liveness fixture, found $($watchModeArchives.Count)."
        }

        Assert-MetadataOnlyArchive -ArchivePath $watchModeArchives[0].FullName
        $watchModeMetadata = Get-Content -LiteralPath (Join-Path $watchModeArchives[0].FullName 'metadata.json') -Raw | ConvertFrom-Json
        if ([string]$watchModeMetadata.Status -ne 'PickerTimedOut') {
            throw "Expected watch-mode fixture Status to be PickerTimedOut, found '$($watchModeMetadata.Status)'."
        }
    }
}
finally {
    if ($watchProcess -and -not $watchProcess.HasExited) {
        Stop-Process -Id $watchProcess.Id -Force
        $watchProcess.WaitForExit()
    }
}

& $BuildOutputPath validate-recipients --config $configPath --max-age-days 30 --output $reportPath
if ($LASTEXITCODE -ne 1) {
    throw "Expected validate-recipients to return 1 for the intentionally invalid fixture, got $LASTEXITCODE."
}

if (-not (Test-Path -LiteralPath $reportPath)) {
    throw 'Recipient validation report was not created.'
}

$reportText = Get-Content -LiteralPath $reportPath -Raw
foreach ($requiredSnippet in @('InvalidEmail', 'DuplicateAlias')) {
    if ($reportText -notmatch [regex]::Escape($requiredSnippet)) {
        throw "Recipient validation report did not contain $requiredSnippet."
    }
}

Write-Host "Smoke test build: $BuildOutputPath"
Write-Host "Unmatched archive fixture: $archivedJobPath"
Write-Host "Recipient validation report: $reportPath"
