# Genera los iconos de las apps (PNG + ICO multi-tamaño) sin herramientas externas.
# Uso: powershell -ExecutionPolicy Bypass -File tools\make-icons.ps1 [-App sheet|docs|all]
param([ValidateSet("sheet", "docs", "all")][string]$App = "all")
Add-Type -AssemblyName System.Drawing

function New-IconBitmap([int]$size, [string]$kind) {
    $bmp = New-Object System.Drawing.Bitmap $size, $size
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'
    $g.Clear([System.Drawing.Color]::Transparent)
    $r = [single]($size * 0.18)
    $pad = [single]([Math]::Max(1, $size * 0.06))
    $w = [single]($size - 2 * $pad)
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = 2 * $r
    $path.AddArc($pad, $pad, $d, $d, 180, 90)
    $path.AddArc($pad + $w - $d, $pad, $d, $d, 270, 90)
    $path.AddArc($pad + $w - $d, $pad + $w - $d, $d, $d, 0, 90)
    $path.AddArc($pad, $pad + $w - $d, $d, $d, 90, 90)
    $path.CloseFigure()
    if ($kind -eq "docs") { $c1 = [System.Drawing.Color]::FromArgb(255, 60, 130, 230); $c2 = [System.Drawing.Color]::FromArgb(255, 30, 80, 170) }
    else { $c1 = [System.Drawing.Color]::FromArgb(255, 38, 160, 110); $c2 = [System.Drawing.Color]::FromArgb(255, 20, 110, 80) }
    $brush = New-Object System.Drawing.Drawing2D.LinearGradientBrush (New-Object System.Drawing.PointF 0, 0), (New-Object System.Drawing.PointF $size, $size), $c1, $c2
    $g.FillPath($brush, $path)
    $white = [System.Drawing.Color]::White

    if ($kind -eq "docs") {
        # Líneas de texto blancas; la última más corta
        $lx = [single]($pad + $w * 0.22); $lw = [single]($w * 0.56)
        $lh = [single]([Math]::Max(1, $w * 0.075)); $gap = [single]($w * 0.15)
        $wb = New-Object System.Drawing.SolidBrush $white
        for ($i = 0; $i -lt 4; $i++) {
            $len = if ($i -eq 3) { $lw * 0.6 } else { $lw }
            $g.FillRectangle($wb, $lx, [single]($pad + $w * 0.24 + $gap * $i), [single]$len, $lh)
        }
    }
    else {
        # Cuadrícula blanca 3x3 con la cabecera rellena
        $gx = [single]($pad + $w * 0.2); $gw = [single]($w * 0.6)
        $cell = $gw / 3
        $g.FillRectangle((New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(230, 255, 255, 255))), $gx, $gx, $gw, $cell)
        $pen = New-Object System.Drawing.Pen $white, ([single]([Math]::Max(1, $size / 28)))
        $g.DrawRectangle($pen, $gx, $gx, $gw, $gw)
        for ($i = 1; $i -lt 3; $i++) {
            $g.DrawLine($pen, $gx + $cell * $i, $gx, $gx + $cell * $i, $gx + $gw)
            $g.DrawLine($pen, $gx, $gx + $cell * $i, $gx + $gw, $gx + $cell * $i)
        }
    }
    $g.Dispose()
    return $bmp
}

function Write-Icons([string]$kind, [string]$outDir, [string]$pngName, [string]$icoName) {
    New-Item -ItemType Directory -Force $outDir | Out-Null
    $sizes = 16, 24, 32, 48, 64, 128, 256
    $pngs = @()
    foreach ($s in $sizes) {
        $bmp = New-IconBitmap $s $kind
        $ms = New-Object System.IO.MemoryStream
        $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
        $pngs += , $ms.ToArray()
        if ($s -eq 256) { $bmp.Save("$outDir\$pngName", [System.Drawing.Imaging.ImageFormat]::Png) }
        $bmp.Dispose()
    }

    # ICO con entradas PNG
    $fs = [System.IO.File]::Create("$outDir\$icoName")
    $bw = New-Object System.IO.BinaryWriter $fs
    $bw.Write([UInt16]0); $bw.Write([UInt16]1); $bw.Write([UInt16]$sizes.Count)
    $offset = 6 + 16 * $sizes.Count
    for ($i = 0; $i -lt $sizes.Count; $i++) {
        $s = $sizes[$i]; $len = $pngs[$i].Length
        $dim = if ($s -ge 256) { 0 } else { $s }
        $bw.Write([byte]$dim); $bw.Write([byte]$dim); $bw.Write([byte]0); $bw.Write([byte]0)
        $bw.Write([UInt16]1); $bw.Write([UInt16]32); $bw.Write([UInt32]$len); $bw.Write([UInt32]$offset)
        $offset += $len
    }
    foreach ($p in $pngs) { $bw.Write($p) }
    $bw.Close()
    Write-Host "Iconos generados: $outDir\$icoName"
}

$src = Join-Path $PSScriptRoot "..\src"
if ($App -in "sheet", "all") { Write-Icons "sheet" "$src\SimpleSheet.App\Assets" "AppIcon.png" "simpleSheet.ico" }
if ($App -in "docs", "all") { Write-Icons "docs" "$src\SimpleDocs.App\Assets" "DocsIcon.png" "simpleDocs.ico" }
