<#
.SYNOPSIS
  Compila, prueba, publica y genera el instalador de simpleSheet.
.EXAMPLE
  .\build.ps1                 # todo
  .\build.ps1 -SkipTests      # sin ejecutar los tests
  .\build.ps1 -SkipInstaller  # solo publicar la app
#>
param(
    [switch]$SkipTests,
    [switch]$SkipInstaller,
    [string]$Configuration = "Release"
)
$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
$version = ([xml](Get-Content "$root\Directory.Build.props")).Project.PropertyGroup.Version
$publishDir = Join-Path $root "artifacts\publish\simpleSheet"

Write-Host "== simpleSheet $version ==" -ForegroundColor Cyan

if (-not $SkipTests) {
    Write-Host "-> Tests" -ForegroundColor Cyan
    dotnet test "$root\tests\SimpleSheet.Tests" -c $Configuration
    if ($LASTEXITCODE -ne 0) { throw "Los tests han fallado" }
}

Write-Host "-> Publicando en $publishDir" -ForegroundColor Cyan
if (Test-Path $publishDir) { Remove-Item $publishDir -Recurse -Force }
dotnet publish "$root\src\SimpleSheet.App\SimpleSheet.App.csproj" -c $Configuration -r win-x64 -p:Platform=x64 `
    -p:PublishReadyToRun=true -o $publishDir
if ($LASTEXITCODE -ne 0) { throw "La publicación ha fallado" }
# Símbolos de depuración: no hacen falta en el instalador.
Get-ChildItem $publishDir -Filter *.pdb -Recurse | Remove-Item -Force

if (-not $SkipInstaller) {
    $iscc = @(
        "${env:ProgramFiles}\Inno Setup 7\ISCC.exe",
        "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
        "${env:ProgramFiles}\Inno Setup 6\ISCC.exe"
    ) | Where-Object { Test-Path $_ } | Select-Object -First 1
    if (-not $iscc) { throw "No se encuentra ISCC.exe (Inno Setup)" }
    Write-Host "-> Instalador con $iscc" -ForegroundColor Cyan
    & $iscc "/DAppVersion=$version" "/DPublishDir=$publishDir" "$root\installer\simpleSheet.iss"
    if ($LASTEXITCODE -ne 0) { throw "Inno Setup ha fallado" }
    Get-ChildItem "$root\artifacts\installer" | Format-Table Name, @{n = "MB"; e = { [math]::Round($_.Length / 1MB, 1) } }
}
