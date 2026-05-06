[CmdletBinding()]
param(
    [switch]$GenerateCatalog
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$driverSourceRoot = Join-Path $repoRoot 'native\PrintRxer.Driver'
$outputRoot = Join-Path $repoRoot 'bin\driver-package\PrintRxer XPS Driver'
$archOutputRoot = Join-Path $outputRoot 'amd64'
$requiredFiles = @(
    'PrintRxerXpsDrv.inf',
    'PrintRxerXpsDrv.gpd',
    'PrintRxer-pipelineconfig.xml'
)

function Get-FirstExistingToolPath {
    param(
        [string[]]$Patterns
    )

    foreach ($pattern in $Patterns) {
        $match = Get-ChildItem $pattern -File -ErrorAction SilentlyContinue |
            Sort-Object FullName -Descending |
            Select-Object -First 1 -ExpandProperty FullName
        if (-not [string]::IsNullOrWhiteSpace($match)) {
            return $match
        }
    }

    return $null
}

foreach ($fileName in $requiredFiles) {
    $sourcePath = Join-Path $driverSourceRoot $fileName
    if (-not (Test-Path -LiteralPath $sourcePath)) {
        throw "Driver scaffold file not found: $sourcePath"
    }
}

$printConfigDll = 'C:\Windows\System32\spool\drivers\x64\3\PrintConfig.dll'
if (-not (Test-Path -LiteralPath $printConfigDll)) {
    throw "Required Microsoft print configuration module was not found: $printConfigDll"
}

$gpdCheck = Get-FirstExistingToolPath -Patterns @(
    'C:\Program Files (x86)\Windows Kits\10\Tools\*\x64\gpdcheck.exe',
    'C:\Program Files\Windows Kits\10\Tools\*\x64\gpdcheck.exe'
)

if (-not $gpdCheck) {
    throw 'Could not locate gpdcheck.exe in the Windows Kits tools directory. For target-machine installs, prefer a prebuilt installer or Install-PrintRxer.ps1 -UsePrebuiltArtifacts.'
}

Remove-Item -LiteralPath $outputRoot -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Path $outputRoot -Force | Out-Null
New-Item -ItemType Directory -Path $archOutputRoot -Force | Out-Null

Copy-Item -LiteralPath (Join-Path $driverSourceRoot 'PrintRxerXpsDrv.inf') -Destination (Join-Path $outputRoot 'PrintRxerXpsDrv.inf') -Force
Copy-Item -LiteralPath (Join-Path $driverSourceRoot 'PrintRxerXpsDrv.gpd') -Destination (Join-Path $archOutputRoot 'PrintRxerXpsDrv.gpd') -Force
Copy-Item -LiteralPath (Join-Path $driverSourceRoot 'PrintRxer-pipelineconfig.xml') -Destination (Join-Path $archOutputRoot 'PrintRxer-pipelineconfig.xml') -Force

Copy-Item -LiteralPath $printConfigDll -Destination (Join-Path $archOutputRoot 'PrintConfig.dll') -Force

& $gpdCheck -n -x -v2 (Join-Path $archOutputRoot 'PrintRxerXpsDrv.gpd')
if ($LASTEXITCODE -ne 0) {
    throw "gpdcheck reported an error while validating $(Join-Path $archOutputRoot 'PrintRxerXpsDrv.gpd')."
}

if ($GenerateCatalog) {
    $inf2Cat = Get-FirstExistingToolPath -Patterns @(
        'C:\Program Files (x86)\Windows Kits\10\bin\*\x86\Inf2Cat.exe',
        'C:\Program Files (x86)\Windows Kits\10\bin\*\x64\Inf2Cat.exe',
        'C:\Program Files\Windows Kits\10\bin\*\x86\Inf2Cat.exe',
        'C:\Program Files\Windows Kits\10\bin\*\x64\Inf2Cat.exe'
    )

    if (-not $inf2Cat) {
        throw 'Could not locate Inf2Cat.exe in the Windows Kits bin directory.'
    }

    & $inf2Cat "/driver:$outputRoot" '/os:10_X64'
    if ($LASTEXITCODE -ne 0) {
        throw 'Inf2Cat failed while generating the unsigned catalog.'
    }
}

Write-Host "Staged driver scaffold in $outputRoot"
if (-not $GenerateCatalog) {
    Write-Host 'Catalog generation was skipped. The next step is to refine the package and sign it for installation.'
}
