[CmdletBinding()]
param(
    [string]$OutputRoot,
    [string]$ReportPath,
    [string]$ManifestPath,
    [string]$InstallerPath,
    [ValidateSet('AgentOnly', 'CustomPrintStack')]
    [string]$InstalledMode = 'CustomPrintStack',
    [switch]$IncludeInstalledState,
    [switch]$AllowCurrentConfig,
    [switch]$AllowCurrentRecipients,
    [switch]$AllowNonDistributionAuditBundle,
    [switch]$SkipNativeBuild,
    [switch]$SkipAgentSmoke,
    [switch]$SkipMarkdownLinks
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($OutputRoot)) {
    $OutputRoot = Join-Path $repoRoot ("tmp\release-gate-" + (Get-Date -Format 'yyyyMMdd-HHmmss'))
}
$OutputRoot = [System.IO.Path]::GetFullPath($OutputRoot)
if ([string]::IsNullOrWhiteSpace($ReportPath)) {
    $ReportPath = Join-Path $OutputRoot 'release-gate-report.json'
}

New-Item -ItemType Directory -Path $OutputRoot -Force | Out-Null

function Add-GateResult {
    param(
        [System.Collections.Generic.List[object]]$Results,
        [string]$Name,
        [string]$Status,
        [string]$Details,
        [string]$ReportPath = '',
        [int]$ExitCode = 0,
        [double]$DurationSeconds = 0
    )

    $Results.Add([pscustomobject]@{
        Name = $Name
        Status = $Status
        Details = $Details
        ReportPath = $ReportPath
        ExitCode = $ExitCode
        DurationSeconds = [Math]::Round($DurationSeconds, 3)
    }) | Out-Null
}

function Invoke-GateCommand {
    param(
        [System.Collections.Generic.List[object]]$Results,
        [string]$Name,
        [string]$Command,
        [string]$SuccessDetails,
        [string]$ReportPath = ''
    )

    $started = Get-Date
    try {
        & ([scriptblock]::Create($Command))
        $exitCode = if ($null -eq $global:LASTEXITCODE) { 0 } else { $global:LASTEXITCODE }
        $duration = ((Get-Date) - $started).TotalSeconds
        if ($exitCode -eq 0) {
            Add-GateResult $Results $Name 'Passed' $SuccessDetails $ReportPath $exitCode $duration
        } else {
            Add-GateResult $Results $Name 'Failed' "Command exited with $exitCode." $ReportPath $exitCode $duration
        }
    } catch {
        $duration = ((Get-Date) - $started).TotalSeconds
        Add-GateResult $Results $Name 'Failed' $_.Exception.Message $ReportPath 1 $duration
    }
}

function Test-PowerShellFileSyntax {
    param([string]$Path)

    $tokens = $null
    $errors = $null
    $null = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
    return @($errors)
}

function Test-MarkdownLinks {
    param([string]$Root)

    $missing = New-Object System.Collections.Generic.List[object]
    $markdownFiles = Get-ChildItem -LiteralPath $Root -Recurse -File -Filter *.md | Where-Object {
        $_.FullName -notmatch '\\(tmp|bin|\.git)\\'
    }

    foreach ($file in $markdownFiles) {
        $text = Get-Content -LiteralPath $file.FullName -Raw
        foreach ($match in [regex]::Matches($text, '\[[^\]]+\]\(([^)]+)\)')) {
            $target = $match.Groups[1].Value
            if ($target -match '^(https?|mailto):' -or $target.StartsWith('#')) {
                continue
            }

            $clean = ($target -split '#')[0]
            if ([string]::IsNullOrWhiteSpace($clean)) {
                continue
            }

            $path = Join-Path (Split-Path -Parent $file.FullName) $clean
            if (-not (Test-Path -LiteralPath $path)) {
                $missing.Add([pscustomobject]@{
                    File = $file.FullName
                    Missing = $target
                }) | Out-Null
            }
        }
    }

    return @($missing.ToArray())
}

$results = New-Object System.Collections.Generic.List[object]
$powershellExe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'

$scriptSyntaxStarted = Get-Date
$syntaxErrors = New-Object System.Collections.Generic.List[object]
foreach ($script in Get-ChildItem -LiteralPath (Join-Path $repoRoot 'tools') -File -Filter *.ps1) {
    foreach ($errorItem in Test-PowerShellFileSyntax -Path $script.FullName) {
        $syntaxErrors.Add([pscustomobject]@{
            File = $script.FullName
            Message = $errorItem.Message
            Extent = $errorItem.Extent.Text
        }) | Out-Null
    }
}
$syntaxReport = Join-Path $OutputRoot 'powershell-syntax-report.json'
$syntaxErrors | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $syntaxReport -Encoding UTF8
Add-GateResult $results 'PowerShell syntax' ($(if ($syntaxErrors.Count -eq 0) { 'Passed' } else { 'Failed' })) ("Syntax errors: {0}" -f $syntaxErrors.Count) $syntaxReport 0 (((Get-Date) - $scriptSyntaxStarted).TotalSeconds)

$agentBuildPath = Join-Path $OutputRoot 'build\PrintRxer.Agent.exe'
Invoke-GateCommand $results 'Managed agent build' ("& '$powershellExe' -ExecutionPolicy Bypass -File '$PSScriptRoot\Build-PrintRxerAgent.ps1' -OutputPath '$agentBuildPath'") "Built $agentBuildPath"

$mailReportRoot = Join-Path $OutputRoot 'mail-template-test'
Invoke-GateCommand $results 'Mail-template test' ("& '$powershellExe' -ExecutionPolicy Bypass -File '$PSScriptRoot\Test-PrintRxerMailTemplates.ps1' -OutputRoot '$mailReportRoot' -BuildOutputPath '$mailReportRoot\PrintRxer.Agent.exe'") 'Mail-template test command completed.' (Join-Path $mailReportRoot 'manual-picker-policy-report.txt')

if ($SkipAgentSmoke) {
    Add-GateResult $results 'Agent smoke test' 'Skipped' 'Skipped by -SkipAgentSmoke.'
} else {
    $agentSmokeRoot = Join-Path $OutputRoot 'agent-smoke-test'
    Invoke-GateCommand $results 'Agent smoke test' ("& '$powershellExe' -ExecutionPolicy Bypass -File '$PSScriptRoot\Test-PrintRxerAgent.ps1' -OutputRoot '$agentSmokeRoot' -BuildOutputPath '$agentSmokeRoot\build\PrintRxer.Agent.exe'") 'Agent smoke test command completed.' (Join-Path $agentSmokeRoot 'recipient-validation.txt')
}

if ($SkipNativeBuild) {
    Add-GateResult $results 'Native monitor build' 'Skipped' 'Skipped by -SkipNativeBuild.'
} else {
    Invoke-GateCommand $results 'Native monitor build' ("& '$powershellExe' -ExecutionPolicy Bypass -File '$PSScriptRoot\Build-PrintRxerPortMonitor.ps1'") 'Native monitor build command completed.'
    Remove-Item -LiteralPath (Join-Path $repoRoot 'PrintRxerPortMonitor.obj'), (Join-Path $repoRoot 'PrintRxerPortMonitor.lib'), (Join-Path $repoRoot 'PrintRxerPortMonitor.exp') -Force -ErrorAction SilentlyContinue
}

if ($IncludeInstalledState) {
    $installedReport = Join-Path $OutputRoot 'installed-state-report.json'
    Invoke-GateCommand $results 'Installed-state verifier' ("& '$powershellExe' -ExecutionPolicy Bypass -File '$PSScriptRoot\Test-PrintRxerInstalledState.ps1' -InstallMode '$InstalledMode' -ReportPath '$installedReport'") 'Installed-state verifier command completed.' $installedReport
} else {
    Add-GateResult $results 'Installed-state verifier' 'Skipped' 'Skipped by default; use -IncludeInstalledState to check this machine.'
}

if (-not [string]::IsNullOrWhiteSpace($ManifestPath)) {
    $manifestReport = Join-Path $OutputRoot 'release-manifest-report.json'
    $manifestCommand = "& '$powershellExe' -ExecutionPolicy Bypass -File '$PSScriptRoot\Test-PrintRxerReleaseManifest.ps1' -ManifestPath '$ManifestPath' -ReportPath '$manifestReport'"
    if ($AllowCurrentConfig) { $manifestCommand += ' -AllowCurrentConfig' }
    if ($AllowCurrentRecipients) { $manifestCommand += ' -AllowCurrentRecipients' }
    if ($AllowNonDistributionAuditBundle) { $manifestCommand += ' -AllowNonDistributionAuditBundle' }
    Invoke-GateCommand $results 'Release-manifest verifier' $manifestCommand 'Release-manifest verifier command completed.' $manifestReport
} else {
    Add-GateResult $results 'Release-manifest verifier' 'Skipped' 'No -ManifestPath supplied.'
}

if (-not [string]::IsNullOrWhiteSpace($InstallerPath)) {
    $installerReport = Join-Path $OutputRoot 'installer-extraction-report.json'
    $extractPath = Join-Path $OutputRoot 'installer-extracted'
    $installerCommand = "& '$powershellExe' -ExecutionPolicy Bypass -File '$PSScriptRoot\Test-PrintRxerInstallerExtraction.ps1' -InstallerPath '$InstallerPath' -ExtractDirectory '$extractPath' -ReportPath '$installerReport'"
    if (-not [string]::IsNullOrWhiteSpace($ManifestPath)) { $installerCommand += " -ManifestPath '$ManifestPath'" }
    if ($AllowCurrentConfig) { $installerCommand += ' -AllowCurrentConfig' }
    if ($AllowCurrentRecipients) { $installerCommand += ' -AllowCurrentRecipients' }
    if ($AllowNonDistributionAuditBundle) { $installerCommand += ' -AllowNonDistributionAuditBundle' }
    Invoke-GateCommand $results 'Installer extraction verifier' $installerCommand 'Installer extraction verifier command completed.' $installerReport
} else {
    Add-GateResult $results 'Installer extraction verifier' 'Skipped' 'No -InstallerPath supplied.'
}

if ($SkipMarkdownLinks) {
    Add-GateResult $results 'Markdown link check' 'Skipped' 'Skipped by -SkipMarkdownLinks.'
} else {
    $markdownStarted = Get-Date
    $missingLinks = @(Test-MarkdownLinks -Root $repoRoot)
    $markdownReport = Join-Path $OutputRoot 'markdown-link-report.json'
    $missingLinks | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $markdownReport -Encoding UTF8
    Add-GateResult $results 'Markdown link check' ($(if ($missingLinks.Count -eq 0) { 'Passed' } else { 'Failed' })) ("Missing links: {0}" -f $missingLinks.Count) $markdownReport 0 (((Get-Date) - $markdownStarted).TotalSeconds)
}

Invoke-GateCommand $results 'Git whitespace check' "git -C '$repoRoot' diff --check" 'git diff --check completed.'

$failed = @($results.ToArray() | Where-Object { $_.Status -eq 'Failed' })
$reportParent = Split-Path -Parent $ReportPath
if (-not [string]::IsNullOrWhiteSpace($reportParent)) {
    New-Item -ItemType Directory -Path $reportParent -Force | Out-Null
}

[pscustomobject]@{
    Tool = 'Test-PrintRxerReleaseGate'
    GeneratedAt = (Get-Date).ToString('o')
    OutputRoot = $OutputRoot
    Passed = $failed.Count -eq 0
    FailedCount = $failed.Count
    Results = @($results.ToArray())
} | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $ReportPath -Encoding UTF8

foreach ($result in $results) {
    Write-Host ("[{0}] {1}: {2}" -f $result.Status.ToUpperInvariant(), $result.Name, $result.Details)
}
Write-Host "Report: $ReportPath"

if ($failed.Count -gt 0) {
    exit 1
}
