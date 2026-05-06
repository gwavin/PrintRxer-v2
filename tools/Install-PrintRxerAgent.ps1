[CmdletBinding()]
param(
    [switch]$RegisterScheduledTask,
    [string]$TaskName = 'PrintRxer Agent',
    [string]$RuntimeUser,
    [switch]$PerUserInteractiveAgent,
    [ValidateSet('Standard', 'Production')]
    [string]$ConfigTemplate = 'Standard',
    [switch]$SkipBuild
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$configDirectory = Join-Path $repoRoot 'config'
$dataDirectory = Join-Path $repoRoot 'data'
$configPath = Join-Path $configDirectory 'printrxer.settings.json'
$sampleConfigPath = Join-Path $configDirectory 'printrxer.settings.sample.json'
$productionConfigPath = Join-Path $configDirectory 'printrxer.settings.production.sample.json'
$recipientPath = Join-Path $dataDirectory 'recipients.csv'
$sampleRecipientPath = Join-Path $dataDirectory 'recipients.sample.csv'
$icaclsExe = Join-Path $env:WINDIR 'System32\icacls.exe'

function Resolve-PrintRxerRuntimeUser {
    param(
        [string]$UserName
    )

    $candidateNames = New-Object 'System.Collections.Generic.List[string]'
    if (-not [string]::IsNullOrWhiteSpace($UserName)) {
        $candidateNames.Add($UserName)
        if (-not $UserName.Contains('\') -and -not $UserName.Contains('@')) {
            $candidateNames.Add("$env:COMPUTERNAME\$UserName")
        }
    } else {
        $candidateNames.Add([Security.Principal.WindowsIdentity]::GetCurrent().Name)
    }

    foreach ($candidate in $candidateNames | Select-Object -Unique) {
        try {
            ([Security.Principal.NTAccount]$candidate).Translate([Security.Principal.SecurityIdentifier]) | Out-Null
            return $candidate
        } catch {
        }
    }

    throw "Runtime user '$UserName' could not be resolved. Use DOMAIN\User or user@domain."
}

function Set-PrintRxerDirectoryAcl {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [string]$UserName
    )

    New-Item -ItemType Directory -Path $Path -Force | Out-Null

    $directories = @((Get-Item -LiteralPath $Path))
    $directories += @(Get-ChildItem -LiteralPath $Path -Recurse -Directory -Force -ErrorAction SilentlyContinue)
    foreach ($directory in $directories | Select-Object -Unique) {
        & $icaclsExe $directory.FullName /inheritance:r /grant:r '*S-1-5-18:(OI)(CI)(F)' '*S-1-5-32-544:(OI)(CI)(F)' ('{0}:(OI)(CI)(M)' -f $UserName) /Q | Out-Null
        if ($LASTEXITCODE -ne 0) {
            throw "Failed to secure directory ACLs on $($directory.FullName)"
        }
    }

    $files = Get-ChildItem -LiteralPath $Path -Recurse -File -Force -ErrorAction SilentlyContinue
    foreach ($file in $files) {
        & $icaclsExe $file.FullName /inheritance:r /grant:r '*S-1-5-18:(F)' '*S-1-5-32-544:(F)' ('{0}:(M)' -f $UserName) /Q | Out-Null
        if ($LASTEXITCODE -ne 0) {
            throw "Failed to secure file ACLs on $($file.FullName)"
        }
    }
}

function Set-PrintRxerApplicationDirectoryAcl {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [string]$UserName
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "Application root not found: $Path"
    }

    $directories = @((Get-Item -LiteralPath $Path))
    $directories += @(Get-ChildItem -LiteralPath $Path -Recurse -Directory -Force -ErrorAction SilentlyContinue | Where-Object {
        $_.FullName -notmatch '\\bin\\logs(\\|$)' -and
        $_.FullName -notmatch '\\bin\\support(\\|$)' -and
        $_.FullName -notmatch '\\bin\\deployment(\\|$)'
    })
    foreach ($directory in $directories | Select-Object -Unique) {
        & $icaclsExe $directory.FullName /inheritance:r /grant:r '*S-1-5-18:(OI)(CI)(F)' '*S-1-5-32-544:(OI)(CI)(F)' ('{0}:(OI)(CI)(RX)' -f $UserName) /Q | Out-Null
        if ($LASTEXITCODE -ne 0) {
            throw "Failed to secure application directory ACLs on $($directory.FullName)"
        }
    }

    $files = Get-ChildItem -LiteralPath $Path -Recurse -File -Force -ErrorAction SilentlyContinue | Where-Object {
        $_.FullName -notmatch '\\bin\\logs(\\|$)' -and
        $_.FullName -notmatch '\\bin\\support(\\|$)' -and
        $_.FullName -notmatch '\\bin\\deployment(\\|$)'
    }
    foreach ($file in $files) {
        & $icaclsExe $file.FullName /inheritance:r /grant:r '*S-1-5-18:(F)' '*S-1-5-32-544:(F)' ('{0}:(RX)' -f $UserName) /Q | Out-Null
        if ($LASTEXITCODE -ne 0) {
            throw "Failed to secure application file ACLs on $($file.FullName)"
        }
    }
}

function Set-PrintRxerAllUsersRuntimeAcl {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    New-Item -ItemType Directory -Path $Path -Force | Out-Null
    & $icaclsExe $Path /inheritance:r /grant:r '*S-1-5-18:(OI)(CI)(F)' '*S-1-5-32-544:(OI)(CI)(F)' '*S-1-5-32-545:(OI)(CI)(M)' /Q | Out-Null
    if ($LASTEXITCODE -ne 0) {
        throw "Failed to secure all-users runtime ACLs on $Path"
    }
}

function Set-PrintRxerAllUsersApplicationAcl {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "Application root not found: $Path"
    }

    & $icaclsExe $Path /inheritance:r /grant:r '*S-1-5-18:(OI)(CI)(F)' '*S-1-5-32-544:(OI)(CI)(F)' '*S-1-5-32-545:(OI)(CI)(RX)' /Q | Out-Null
    if ($LASTEXITCODE -ne 0) {
        throw "Failed to secure all-users application ACLs on $Path"
    }
}

$resolvedRuntimeUser = Resolve-PrintRxerRuntimeUser -UserName $RuntimeUser

New-Item -ItemType Directory -Path $configDirectory -Force | Out-Null
New-Item -ItemType Directory -Path $dataDirectory -Force | Out-Null

if (-not (Test-Path -LiteralPath $configPath)) {
    $seedConfigPath = if ($ConfigTemplate -eq 'Production' -and (Test-Path -LiteralPath $productionConfigPath)) { $productionConfigPath } else { $sampleConfigPath }
    Copy-Item -LiteralPath $seedConfigPath -Destination $configPath -Force
    Write-Host "Created $configPath"
}

if (-not (Test-Path -LiteralPath $recipientPath)) {
    Copy-Item -LiteralPath $sampleRecipientPath -Destination $recipientPath -Force
    Write-Host "Created $recipientPath"
}

$config = Get-Content -LiteralPath $configPath -Raw | ConvertFrom-Json
$legacyProgramDataRoot = Join-Path $env:ProgramData 'printRxer'
$separatedWorkingRoot = Join-Path $legacyProgramDataRoot 'work'
if ($config.Paths -and
    [string]::Equals([Environment]::ExpandEnvironmentVariables([string]$config.Paths.WorkingRoot).TrimEnd('\'), $legacyProgramDataRoot.TrimEnd('\'), [System.StringComparison]::OrdinalIgnoreCase)) {
    $config.Paths.WorkingRoot = '%ProgramData%\printRxer\work'
    $config | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $configPath -Encoding UTF8
    Write-Host "Updated WorkingRoot to separated runtime data root: $separatedWorkingRoot"
}

if ($PerUserInteractiveAgent) {
    if (-not $config.Processing) {
        $config | Add-Member -MemberType NoteProperty -Name Processing -Value ([pscustomobject]@{})
    }
    $config.Processing | Add-Member -MemberType NoteProperty -Name RequireJobOwnerMatch -Value $true -Force
    $config | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $configPath -Encoding UTF8
    Write-Host "Enabled per-user job ownership matching in $configPath"
}

$workingRoot = [Environment]::ExpandEnvironmentVariables([string]$config.Paths.WorkingRoot)
if (-not [System.IO.Path]::IsPathRooted($workingRoot)) {
    $workingRoot = [System.IO.Path]::GetFullPath((Join-Path $configDirectory $workingRoot))
}

$recipientSource = [Environment]::ExpandEnvironmentVariables([string]$config.Paths.RecipientsCsvPath)
if (-not [System.IO.Path]::IsPathRooted($recipientSource)) {
    $recipientSource = [System.IO.Path]::GetFullPath((Join-Path $configDirectory $recipientSource))
}

if ([System.IO.Path]::GetExtension($recipientSource) -ieq '.csv') {
    $recipientDirectory = Split-Path -Parent $recipientSource
} else {
    $recipientDirectory = $recipientSource
}

$workingDirectories = @(
    $workingRoot,
    (Join-Path $workingRoot 'incoming'),
    (Join-Path $workingRoot 'processing'),
    (Join-Path $workingRoot 'archive'),
    (Join-Path $workingRoot 'archive\\drafts'),
    (Join-Path $workingRoot 'archive\\sent'),
    (Join-Path $workingRoot 'archive\\unmatched'),
    (Join-Path $workingRoot 'archive\\failed'),
    (Join-Path $workingRoot 'logs'),
    $recipientDirectory
)
foreach ($directory in $workingDirectories | Select-Object -Unique) {
    New-Item -ItemType Directory -Path $directory -Force | Out-Null
}

if ($PerUserInteractiveAgent -and $workingRoot.StartsWith($env:ProgramData, [System.StringComparison]::OrdinalIgnoreCase)) {
    Set-PrintRxerAllUsersRuntimeAcl -Path $workingRoot
} elseif ($workingRoot.StartsWith($env:ProgramData, [System.StringComparison]::OrdinalIgnoreCase)) {
    Set-PrintRxerDirectoryAcl -Path $workingRoot -UserName $resolvedRuntimeUser
}
if ($PerUserInteractiveAgent -and
    $recipientDirectory -and
    -not $recipientDirectory.StartsWith($workingRoot, [System.StringComparison]::OrdinalIgnoreCase) -and
    $recipientDirectory.StartsWith($env:ProgramData, [System.StringComparison]::OrdinalIgnoreCase)) {
    Set-PrintRxerAllUsersApplicationAcl -Path $recipientDirectory
} elseif ($recipientDirectory -and
    -not $recipientDirectory.StartsWith($workingRoot, [System.StringComparison]::OrdinalIgnoreCase) -and
    $recipientDirectory.StartsWith($env:ProgramData, [System.StringComparison]::OrdinalIgnoreCase)) {
    Set-PrintRxerDirectoryAcl -Path $recipientDirectory -UserName $resolvedRuntimeUser
}

$existingRecipientFiles = Get-ChildItem -LiteralPath $recipientDirectory -File -ErrorAction SilentlyContinue | Where-Object {
    @('.csv', '.xlsx', '.xlsm') -contains $_.Extension.ToLowerInvariant()
}
if (-not $existingRecipientFiles) {
    $seedRecipientPath = if (Test-Path -LiteralPath $sampleRecipientPath) { $sampleRecipientPath } else { $recipientPath }
    Copy-Item -LiteralPath $seedRecipientPath -Destination (Join-Path $recipientDirectory 'recipients.sample.csv') -Force
    Write-Host "Seeded recipient folder $recipientDirectory"
}

$exePath = Join-Path $repoRoot 'bin\PrintRxer.Agent.exe'
if ($SkipBuild) {
    if (-not (Test-Path -LiteralPath $exePath)) {
        throw "Prebuilt agent executable not found: $exePath"
    }
} else {
    & (Join-Path $PSScriptRoot 'Build-PrintRxerAgent.ps1')
}

if ($PerUserInteractiveAgent -and $repoRoot.StartsWith($env:ProgramData, [System.StringComparison]::OrdinalIgnoreCase)) {
    Set-PrintRxerAllUsersApplicationAcl -Path $repoRoot
    Write-Host "Secured application root $repoRoot for all-users read/execute runtime access"
} elseif ($repoRoot.StartsWith($env:ProgramData, [System.StringComparison]::OrdinalIgnoreCase) -and
    -not $workingRoot.StartsWith($repoRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
    Set-PrintRxerApplicationDirectoryAcl -Path $repoRoot -UserName $resolvedRuntimeUser
    Write-Host "Secured application root $repoRoot for read/execute runtime access"
}

if ($RegisterScheduledTask) {
    $wscriptPath = Join-Path $env:WINDIR 'System32\wscript.exe'
    $launcherPath = Join-Path $PSScriptRoot 'Run-PrintRxerAgentHidden.vbs'
    $arguments = '//B //Nologo "{0}"' -f $launcherPath
    $action = New-ScheduledTaskAction -Execute $wscriptPath -Argument $arguments -WorkingDirectory $repoRoot
    $logonTrigger = if ($PerUserInteractiveAgent) {
        New-ScheduledTaskTrigger -AtLogOn
    } else {
        New-ScheduledTaskTrigger -AtLogOn -User $resolvedRuntimeUser
    }
    $triggers = @($logonTrigger)
    $principal = if ($PerUserInteractiveAgent) {
        New-ScheduledTaskPrincipal -GroupId 'BUILTIN\Users' -RunLevel Limited
    } else {
        New-ScheduledTaskPrincipal -UserId $resolvedRuntimeUser -LogonType Interactive -RunLevel Limited
    }
    $settings = New-ScheduledTaskSettingsSet `
        -AllowStartIfOnBatteries `
        -DontStopIfGoingOnBatteries `
        -StartWhenAvailable `
        -MultipleInstances IgnoreNew `
        -RestartCount 999 `
        -RestartInterval (New-TimeSpan -Minutes 1) `
        -ExecutionTimeLimit (New-TimeSpan -Seconds 0)

    Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $triggers -Principal $principal -Settings $settings -Description 'PrintRxer agent worker' -Force | Out-Null
    Write-Host "Registered scheduled task $TaskName"
}

Write-Host "Config: $configPath"
Write-Host "Config template: $ConfigTemplate"
Write-Host "Recipients source: $recipientSource"
Write-Host "Runtime user: $resolvedRuntimeUser"
Write-Host "Per-user interactive agent: $([bool]$PerUserInteractiveAgent)"
