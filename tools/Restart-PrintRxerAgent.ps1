[CmdletBinding()]
param(
    [string]$TaskName = 'PrintRxer Agent',
    [switch]$ShowConsole
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$configPath = Join-Path $repoRoot 'config\printrxer.settings.json'
$exePath = Join-Path $repoRoot 'bin\PrintRxer.Agent.exe'

Get-Process -Name 'PrintRxer.Agent' -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Seconds 1

$taskStarted = $false
try {
    Start-ScheduledTask -TaskName $TaskName -ErrorAction Stop
    $taskStarted = $true
    Write-Host "Requested restart of scheduled task '$TaskName'."
}
catch {
    if (-not (Test-Path -LiteralPath $exePath)) {
        throw "Agent executable not found: $exePath"
    }

    if (-not (Test-Path -LiteralPath $configPath)) {
        throw "Agent config file not found: $configPath"
    }

    $arguments = @('watch', '--config', $configPath)
    if ($ShowConsole) {
        $arguments += '--show-console'
    }

    Start-Process -FilePath $exePath -ArgumentList $arguments -WindowStyle Hidden | Out-Null
    Write-Host 'Started PrintRxer.Agent directly in the background.'
}

if ($taskStarted) {
    Start-Sleep -Seconds 4
}

$process = Get-Process -Name 'PrintRxer.Agent' -ErrorAction SilentlyContinue | Select-Object -First 1
if ($process) {
    Write-Host ("PrintRxer.Agent is running with PID {0}." -f $process.Id)
}
else {
    Write-Warning 'PrintRxer.Agent is not running yet.'
}
