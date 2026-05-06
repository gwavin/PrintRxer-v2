[CmdletBinding()]
param(
    [switch]$UnregisterScheduledTask,
    [string]$TaskName = 'PrintRxer Agent'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ($UnregisterScheduledTask) {
    $task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    if ($task) {
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
        Write-Host "Removed scheduled task $TaskName"
    }
}
