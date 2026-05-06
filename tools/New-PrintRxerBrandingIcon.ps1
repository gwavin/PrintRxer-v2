[CmdletBinding()]
param(
    [string]$SourceImagePath,
    [string]$OutputPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($SourceImagePath)) {
    $SourceImagePath = Join-Path $env:ProgramData 'printRxer\data\Images\mncms_400x400.jpg'
}
if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $repoRoot 'bin\branding\printRxer-installer.ico'
}

function Test-ReadableFile {
    param(
        [string]$Path
    )

    try {
        return (Test-Path -LiteralPath $Path -PathType Leaf)
    }
    catch {
        return $false
    }
}

function Draw-FallbackBrand {
    param(
        [System.Drawing.Graphics]$Graphics,
        [int]$TargetSize
    )

    $Graphics.Clear([System.Drawing.Color]::White)
    $Graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
    $Graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $Graphics.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $Graphics.CompositingQuality = [System.Drawing.Drawing2D.CompositingQuality]::HighQuality

    $backgroundBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 241, 247, 244))
    $borderPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(255, 33, 98, 74), 10)
    $textBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 33, 98, 74))
    try {
        $margin = 18
        $Graphics.FillRectangle($backgroundBrush, $margin, $margin, $TargetSize - ($margin * 2), $TargetSize - ($margin * 2))
        $Graphics.DrawRectangle($borderPen, $margin, $margin, $TargetSize - ($margin * 2), $TargetSize - ($margin * 2))

        $font = New-Object System.Drawing.Font ([System.Drawing.FontFamily]::GenericSansSerif), 88, ([System.Drawing.FontStyle]::Bold), ([System.Drawing.GraphicsUnit]::Pixel)
        $format = New-Object System.Drawing.StringFormat
        try {
            $format.Alignment = [System.Drawing.StringAlignment]::Center
            $format.LineAlignment = [System.Drawing.StringAlignment]::Center
            $Graphics.DrawString('Rx', $font, $textBrush, (New-Object System.Drawing.RectangleF(0, 0, $TargetSize, $TargetSize)), $format)
        }
        finally {
            $format.Dispose()
            $font.Dispose()
        }
    }
    finally {
        $backgroundBrush.Dispose()
        $borderPen.Dispose()
        $textBrush.Dispose()
    }
}

$useFallbackBrand = -not (Test-ReadableFile -Path $SourceImagePath)
if ($useFallbackBrand) {
    Write-Warning ("Brand image not available at '{0}'. Using generated fallback installer icon." -f $SourceImagePath)
}

Add-Type -AssemblyName System.Drawing
if (-not ('PrintRxerIconNativeMethods' -as [type])) {
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;

public static class PrintRxerIconNativeMethods
{
    [DllImport("user32.dll", SetLastError = true)]
    public static extern bool DestroyIcon(IntPtr hIcon);
}
"@
}

$outputDirectory = Split-Path -Parent $OutputPath
New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null

$targetSize = 256
$sourceImage = $null
if (-not $useFallbackBrand) {
    $sourceImage = [System.Drawing.Image]::FromFile($SourceImagePath)
}
try {
    $bitmap = New-Object System.Drawing.Bitmap $targetSize, $targetSize
    try {
        $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
        try {
            if ($useFallbackBrand) {
                Draw-FallbackBrand -Graphics $graphics -TargetSize $targetSize
            }
            else {
                $graphics.Clear([System.Drawing.Color]::White)
                $graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
                $graphics.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
                $graphics.CompositingQuality = [System.Drawing.Drawing2D.CompositingQuality]::HighQuality

                $scale = [Math]::Min($targetSize / [double]$sourceImage.Width, $targetSize / [double]$sourceImage.Height)
                $scaledWidth = [int][Math]::Round($sourceImage.Width * $scale)
                $scaledHeight = [int][Math]::Round($sourceImage.Height * $scale)
                $offsetX = [int][Math]::Floor(($targetSize - $scaledWidth) / 2)
                $offsetY = [int][Math]::Floor(($targetSize - $scaledHeight) / 2)

                $graphics.DrawImage($sourceImage, $offsetX, $offsetY, $scaledWidth, $scaledHeight)
            }
        }
        finally {
            $graphics.Dispose()
        }

        $iconHandle = $bitmap.GetHicon()
        try {
            $icon = [System.Drawing.Icon]::FromHandle($iconHandle)
            try {
                $fileStream = [System.IO.File]::Create($OutputPath)
                try {
                    $icon.Save($fileStream)
                }
                finally {
                    $fileStream.Dispose()
                }
            }
            finally {
                $icon.Dispose()
            }
        }
        finally {
            [PrintRxerIconNativeMethods]::DestroyIcon($iconHandle) | Out-Null
        }
    }
    finally {
        $bitmap.Dispose()
    }
}
finally {
    if ($sourceImage) {
        $sourceImage.Dispose()
    }
}

Write-Host "Brand icon: $OutputPath"
