[CmdletBinding()]
param(
    [string]$OutputPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$defaultOutputDirectory = Join-Path $repoRoot 'bin'
if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $defaultOutputDirectory 'PrintRxer.Agent.exe'
}
$outputDirectory = Split-Path -Parent $OutputPath
$frameworkPath = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319'
$wpfPath = Join-Path $frameworkPath 'WPF'
$compilerPath = Join-Path $frameworkPath 'csc.exe'

if (-not (Test-Path -LiteralPath $compilerPath)) {
    throw "C# compiler not found at $compilerPath"
}

New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null

$references = @(
    (Join-Path $frameworkPath 'Microsoft.CSharp.dll'),
    (Join-Path $frameworkPath 'Microsoft.VisualBasic.dll'),
    (Join-Path $frameworkPath 'System.Drawing.dll'),
    (Join-Path $frameworkPath 'System.Runtime.Serialization.dll'),
    (Join-Path $frameworkPath 'System.ServiceProcess.dll'),
    (Join-Path $frameworkPath 'System.Windows.Forms.dll'),
    (Join-Path $frameworkPath 'System.Xaml.dll'),
    (Join-Path $frameworkPath 'System.Web.Extensions.dll'),
    (Join-Path $frameworkPath 'System.Xml.Linq.dll'),
    (Join-Path $wpfPath 'WindowsBase.dll'),
    (Join-Path $wpfPath 'PresentationCore.dll'),
    (Join-Path $wpfPath 'PresentationFramework.dll'),
    (Join-Path $wpfPath 'ReachFramework.dll'),
    (Join-Path $wpfPath 'System.Printing.dll')
)

$referenceArguments = $references | ForEach-Object { '/reference:"{0}"' -f $_ }
$sourceDirectory = Join-Path $repoRoot 'agent'
$sourcePaths = Get-ChildItem -Path $sourceDirectory -Filter '*.cs' -Recurse |
    Sort-Object FullName |
    Select-Object -ExpandProperty FullName

if (-not $sourcePaths -or $sourcePaths.Count -eq 0) {
    throw "No agent source files were found under $sourceDirectory"
}

& $compilerPath `
    /nologo `
    /target:exe `
    /platform:x64 `
    ('/out:{0}' -f $OutputPath) `
    $referenceArguments `
    $sourcePaths

if ($LASTEXITCODE -ne 0) {
    throw "Compilation failed with exit code $LASTEXITCODE"
}

Write-Host "Built $OutputPath"
