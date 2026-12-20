# build_exe.ps1 · Empaqueta DocuStudio Pro como aplicacion de escritorio .exe (Windows)
# Requisitos previos: tener uv instalado y el repositorio de DocuStudioPro descargado.
# Ejecutar desde PowerShell dentro de la carpeta del proyecto:
#   Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
#   .\build_exe.ps1

$ErrorActionPreference = "Stop"
$env:PYTHONIOENCODING = "utf-8"

Write-Host "Instalando PyInstaller..." -ForegroundColor Cyan
uv pip install pyinstaller

Write-Host "Empaquetando DocuStudio Pro (.exe, modo ventana)..." -ForegroundColor Cyan
pyinstaller `
    --name "DocuStudio Pro" `
    --onedir `
    --windowed `
    --add-data "core;core" `
    --add-data "ARCHITECTURE.md;." `
    --add-data "README.md;." `
    --add-data "MEMORY.md;." `
    main.py

Write-Host "Listo." -ForegroundColor Green
Write-Host "El ejecutable queda en: dist`\DocuStudio Pro\DocuStudio Pro.exe" -ForegroundColor Green
Write-Host "Copia toda la carpeta dist\DocuStudio Pro a donde quieras y ejecuta DocuStudio Pro.exe" -ForegroundColor Green
