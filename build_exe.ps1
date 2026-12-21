# build_exe.ps1 · Empaqueta DocuStudio Pro como aplicacion de escritorio .exe (Windows)
# Requisitos previos: tener uv instalado y el repositorio de DocuStudioPro descargado.
# Ejecutar desde PowerShell dentro de la carpeta del proyecto:
#   Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
#   .\build_exe.ps1

$ErrorActionPreference = "Stop"
$env:PYTHONIOENCODING = "utf-8"

if (-not (Test-Path "assets\flet-windows.zip")) {
    Write-Host "Empaquetando el cliente de escritorio de Flet..." -ForegroundColor Cyan
    uv run python bundle_flet_client.py
}

Write-Host "Empaquetando DocuStudio Pro (.exe, modo ventana)..." -ForegroundColor Cyan
uv run --with pyinstaller pyinstaller `
    --noconfirm `
    --name "DocuStudio Pro" `
    --onedir `
    --windowed `
    --icon "assets\docustudio.ico" `
    --collect-data flet `
    --add-data "core;core" `
    --add-data "assets\flet-windows.zip;flet_desktop\app" `
    --add-data "ARCHITECTURE.md;." `
    --add-data "README.md;." `
    --add-data "MEMORY.md;." `
    main.py

if (-not (Test-Path "dist" -PathType Container) -or -not (Get-ChildItem -Path "dist")) {
    throw "No se encontró contenido válido en dist/ tras ejecutar PyInstaller."
}

$zipPath = "DocuStudioPro-Windows.zip"
if (Test-Path $zipPath) {
    Remove-Item -Path $zipPath -Force
}

Write-Host "Comprimiendo contenido de dist/ en $zipPath..." -ForegroundColor Cyan
Compress-Archive -Path "dist\*" -DestinationPath $zipPath -Force

Write-Host "Listo." -ForegroundColor Green
Write-Host "El ejecutable queda en: dist`\DocuStudio Pro\DocuStudio Pro.exe" -ForegroundColor Green
Write-Host "Paquete ZIP generado en: $zipPath" -ForegroundColor Green
Write-Host "Para instalarlo en el PC con acceso directo en el escritorio: .\install.ps1" -ForegroundColor Green
