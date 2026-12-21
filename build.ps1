<#
.SYNOPSIS
  Compila, prueba, publica las apps de simpleOffice y genera un único instalador.
.DESCRIPTION
  Todas las apps se instalan en la misma carpeta y comparten el runtime de .NET y de
  Windows App SDK (~300 MB). Tras publicar cada app por separado, los archivos se reparten en:
    artifacts\stage\common\<archivo>    idénticos en todas las apps (siempre se instalan)
    artifacts\stage\<app>\<archivo>     propios de cada app (solo si se elige esa app)
  Si un mismo archivo existe en dos apps con contenido distinto, la compilación se detiene:
  instalarlos en la misma carpeta haría que una app sobrescribiera a la otra.
.EXAMPLE
  .\build.ps1                 # todo
  .\build.ps1 -SkipTests      # sin ejecutar los tests
  .\build.ps1 -SkipInstaller  # solo publicar las apps
#>
param(
    [switch]$SkipTests,
    [switch]$SkipInstaller,
    [string]$Configuration = "Release"
)
$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
$version = ([xml](Get-Content "$root\Directory.Build.props")).Project.PropertyGroup.Version
$apps = [ordered]@{
    "simpleSheet" = "src\SimpleSheet.App\SimpleSheet.App.csproj"
    "simpleDocs"  = "src\SimpleDocs.App\SimpleDocs.App.csproj"
}
$publishRoot = Join-Path $root "artifacts\publish"
$stageRoot = Join-Path $root "artifacts\stage"

Write-Host "== simpleOffice $version ==" -ForegroundColor Cyan

if (-not $SkipTests) {
    foreach ($tests in "SimpleOffice.Localization.Tests", "SimpleSheet.Tests", "SimpleDocs.Tests") {
        Write-Host "-> Tests: $tests" -ForegroundColor Cyan
        dotnet test "$root\tests\$tests" -c $Configuration
        if ($LASTEXITCODE -ne 0) { throw "Los tests de $tests han fallado" }
    }
}

# ---------- Publicar cada app ----------
foreach ($app in $apps.Keys) {
    $out = Join-Path $publishRoot $app
    Write-Host "-> Publicando $app en $out" -ForegroundColor Cyan
    if (Test-Path $out) { Remove-Item $out -Recurse -Force }
    dotnet publish (Join-Path $root $apps[$app]) -c $Configuration -r win-x64 -p:Platform=x64 `
        -p:PublishReadyToRun=true -o $out
    if ($LASTEXITCODE -ne 0) { throw "La publicación de $app ha fallado" }
    # Símbolos de depuración: no hacen falta en el instalador.
    Get-ChildItem $out -Filter *.pdb -Recurse | Remove-Item -Force
}

# ---------- Repartir en común / propio de cada app ----------
Write-Host "-> Separando archivos comunes" -ForegroundColor Cyan
if (Test-Path $stageRoot) { Remove-Item $stageRoot -Recurse -Force }
$files = @{}   # ruta relativa -> @{ app -> hash }
foreach ($app in $apps.Keys) {
    $base = Join-Path $publishRoot $app
    foreach ($f in Get-ChildItem $base -File -Recurse) {
        $rel = $f.FullName.Substring($base.Length + 1)
        if (-not $files.ContainsKey($rel)) { $files[$rel] = @{} }
        $files[$rel][$app] = (Get-FileHash $f.FullName -Algorithm SHA256).Hash
    }
}
$conflicts = @()
$stats = @{ common = 0 }
foreach ($rel in $files.Keys) {
    $byApp = $files[$rel]
    $hashes = @($byApp.Values | Select-Object -Unique)
    if ($hashes.Count -gt 1) { $conflicts += "$rel ($($byApp.Keys -join ', '))"; continue }
    if ($byApp.Count -eq $apps.Count) { $target = "common"; $source = @($byApp.Keys)[0] }
    elseif ($byApp.Count -eq 1) { $target = @($byApp.Keys)[0]; $source = $target }
    else { $conflicts += "$rel (solo en $($byApp.Keys -join ', '))"; continue }
    $dest = Join-Path (Join-Path $stageRoot $target) $rel
    New-Item -ItemType Directory -Force (Split-Path $dest) | Out-Null
    Copy-Item (Join-Path (Join-Path $publishRoot $source) $rel) $dest
    $stats[$target] = 1 + $stats[$target]
}
if ($conflicts.Count -gt 0) {
    throw "Archivos que no se pueden compartir en la misma carpeta:`n  " + ($conflicts -join "`n  ")
}
foreach ($k in $stats.Keys) {
    $size = (Get-ChildItem (Join-Path $stageRoot $k) -File -Recurse | Measure-Object Length -Sum).Sum
    Write-Host ("   {0,-12} {1,5} archivos  {2,7:N1} MB" -f $k, $stats[$k], ($size / 1MB))
}

# ---------- Instalador ----------
if (-not $SkipInstaller) {
    $iscc = @(
        "${env:ProgramFiles}\Inno Setup 7\ISCC.exe",
        "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
        "${env:ProgramFiles}\Inno Setup 6\ISCC.exe"
    ) | Where-Object { Test-Path $_ } | Select-Object -First 1
    if (-not $iscc) { throw "No se encuentra ISCC.exe (Inno Setup)" }
    Write-Host "-> Instalador con $iscc" -ForegroundColor Cyan
    & $iscc "/DAppVersion=$version" "/DStageDir=$stageRoot" "$root\installer\simpleOffice.iss"
    if ($LASTEXITCODE -ne 0) { throw "Inno Setup ha fallado" }
    Get-ChildItem "$root\artifacts\installer" | Format-Table Name, @{n = "MB"; e = { [math]::Round($_.Length / 1MB, 1) } }
}
