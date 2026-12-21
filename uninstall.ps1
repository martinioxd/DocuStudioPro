# uninstall.ps1 · Desinstala DocuStudio Pro del PC
# Borra la copia instalada, los accesos directos (Escritorio e Inicio) y los ajustes guardados.
#
# Uso (desde PowerShell):
#   Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
#   .\uninstall.ps1

param(
    [string]$InstallDir = (Join-Path $env:LOCALAPPDATA "Programs\DocuStudio Pro")
)

$ErrorActionPreference = "Stop"
$appName = "DocuStudio Pro"

Get-Process -Name $appName -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Milliseconds 600

foreach ($dir in @([Environment]::GetFolderPath("Desktop"), [Environment]::GetFolderPath("Programs"))) {
    $lnk = Join-Path $dir "$appName.lnk"
    if (Test-Path -LiteralPath $lnk) {
        Remove-Item -LiteralPath $lnk -Force
        Write-Host "Acceso directo eliminado: $lnk" -ForegroundColor Yellow
    }
}

if (Test-Path -LiteralPath $InstallDir) {
    Remove-Item -LiteralPath $InstallDir -Recurse -Force
    Write-Host "Carpeta eliminada: $InstallDir" -ForegroundColor Yellow
}

$settings = Join-Path $env:APPDATA "DocuStudioPro"
if (Test-Path -LiteralPath $settings) {
    Remove-Item -LiteralPath $settings -Recurse -Force
    Write-Host "Ajustes eliminados: $settings" -ForegroundColor Yellow
}

Write-Host "DocuStudio Pro desinstalado." -ForegroundColor Green
