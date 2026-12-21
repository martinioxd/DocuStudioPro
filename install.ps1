# install.ps1 · Instala DocuStudio Pro en el PC y crea los accesos directos
# - Copia la app a %LOCALAPPDATA%\Programs\DocuStudio Pro (no depende de la carpeta del proyecto)
# - Crea "DocuStudio Pro" en el Escritorio y en el menú Inicio (aparece en Apps instaladas)
#
# Uso (desde PowerShell, dentro de la carpeta del proyecto):
#   Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
#   .\install.ps1
#
# Requiere haber empaquetado antes: .\build_exe.ps1

param(
    [string]$Source = (Join-Path $PSScriptRoot "dist\DocuStudio Pro"),
    [string]$InstallDir = (Join-Path $env:LOCALAPPDATA "Programs\DocuStudio Pro")
)

$ErrorActionPreference = "Stop"
$appName = "DocuStudio Pro"
$sourceExe = Join-Path $Source "$appName.exe"

if (-not (Test-Path -LiteralPath $sourceExe)) {
    throw "No se encontro $sourceExe. Ejecuta antes .\build_exe.ps1"
}

# Cierra cualquier instancia abierta para poder reemplazar archivos
Get-Process -Name $appName -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Milliseconds 600

if (Test-Path -LiteralPath $InstallDir) {
    Remove-Item -LiteralPath $InstallDir -Recurse -Force
}
New-Item -ItemType Directory -Path $InstallDir -Force | Out-Null
Copy-Item -Path (Join-Path $Source "*") -Destination $InstallDir -Recurse -Force

$exe = Join-Path $InstallDir "$appName.exe"

function New-AppShortcut([string]$LinkPath) {
    $shell = New-Object -ComObject WScript.Shell
    $lnk = $shell.CreateShortcut($LinkPath)
    $lnk.TargetPath = $exe
    $lnk.WorkingDirectory = $InstallDir
    $lnk.IconLocation = "$exe,0"
    $lnk.Description = "DocuStudio Pro · Documentos ejecutivos editables"
    $lnk.Save()
}

$desktop = [Environment]::GetFolderPath("Desktop")
$programs = [Environment]::GetFolderPath("Programs")
New-AppShortcut (Join-Path $desktop "$appName.lnk")
New-AppShortcut (Join-Path $programs "$appName.lnk")

Write-Host "Instalado en: $InstallDir" -ForegroundColor Green
Write-Host "Acceso directo en el escritorio: $(Join-Path $desktop "$appName.lnk")" -ForegroundColor Green
Write-Host "Acceso directo en Inicio > Apps: $(Join-Path $programs "$appName.lnk")" -ForegroundColor Green
