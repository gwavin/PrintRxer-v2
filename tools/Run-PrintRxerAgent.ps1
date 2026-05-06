[CmdletBinding()]
param(
    [ValidateSet('watch', 'process-once', 'generate-sample', 'self-test', 'validate-recipients')]
    [string]$Command = 'watch',
    [string[]]$Lines,
    [string]$Recipient,
    [string]$OutputPath,
    [int]$MaxAgeDays = 30,
    [switch]$ShowConsole
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$configPath = Join-Path $repoRoot 'config\printrxer.settings.json'
$exePath = Join-Path $repoRoot 'bin\PrintRxer.Agent.exe'

if (-not (Test-Path -LiteralPath $exePath)) {
    & (Join-Path $PSScriptRoot 'Build-PrintRxerAgent.ps1')
}

$arguments = New-Object System.Collections.Generic.List[string]
$arguments.Add($Command)
$arguments.Add('--config')
$arguments.Add($configPath)

if ($Lines) {
    foreach ($line in $Lines) {
        $arguments.Add('--line')
        $arguments.Add($line)
    }
}

if ($Recipient) {
    $arguments.Add('--recipient')
    $arguments.Add($Recipient)
}

if ($OutputPath) {
    $arguments.Add('--output')
    $arguments.Add($OutputPath)
}

if ($Command -eq 'validate-recipients') {
    $arguments.Add('--max-age-days')
    $arguments.Add($MaxAgeDays.ToString())
}

if ($Command -eq 'watch' -and -not $ShowConsole) {
    Start-Process -FilePath $exePath -ArgumentList $arguments -WorkingDirectory $repoRoot -WindowStyle Hidden | Out-Null
    Write-Host 'Started PrintRxer.Agent in the background.'
    return
}

if ($ShowConsole) {
    $arguments.Add('--show-console')
}

& $exePath $arguments
