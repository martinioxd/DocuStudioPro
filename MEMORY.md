# Memoria del proyecto

- [2026-12-19] App completa: `main.py` (Flet 1.1.4 con Crear, Editor, Multimedia, Excel, Exportar, modo oscuro, FilePicker nativo y modo smoke), núcleo en `core/`, `tests/test_core.py`, `README.md` y `ARCHITECTURE.md`.
- Decisiones: campos con `OutlineInputBorder` por estados (sin APIs obsoletas); fórmulas en sintaxis internacional (`SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `IFERROR`); gráficos nativos en PPTX/XLSX y PNG en DOCX/PDF; claves en RAM salvo «Recordar en este PC»; autodestrucción del `.exe` solo en modo congelado.
- Verificado: `uv run python main.py --smoke` → 32 comprobaciones OK y 0 fallos; `uv run python -m unittest discover -s tests -v` → 26 tests OK.
- [2026-12-19] `.exe` generado con PyInstaller (`--onedir --windowed`): `dist\DocuStudio Pro\DocuStudio Pro.exe` (31 MB). Código fuente commitado en git (commit 228a4e4). `.gitignore` ignora `dist/`, `build/`, `.venv` → el `.exe` NO se sube a GitHub.
- [2026-12-19] Instalación de escritorio: icono propio (`assets/docustudio.ico`), `bundle_flet_client.py`, `install.ps1` (copia a `%LOCALAPPDATA%\Programs\DocuStudio Pro` + accesos directos en Escritorio e Inicio) y `uninstall.ps1`; `privacy.py` borra también los accesos directos al usar «Cerrar y Borrar App».
- Decisiones: PyInstaller necesitaba `collect_data_files('flet')` (icons.json/cupertino_icons.json) y el cliente Flet incrustado en `_internal\flet_desktop\app\flet-windows.zip`; sin ello el `.exe` salía con código 1. `assets/flet-windows.zip` está en `.gitignore`.
- Verificado: instalado en `%LOCALAPPDATA%\Programs\DocuStudio Pro`, ventana «DocuStudio Pro» abierta y respondiendo; smoke del `.exe` instalado rc=0; 26 tests OK.
- [2026-12-20] Detector IA ampliado a narrativa/cuentos y estilometría: añadido `NARRATIVE_AI_PHRASES`, `find_ai_phrases`, `analyze_ai_signals` (índice 0-100% con clichés narrativos/corporativos, adverbios `-mente`, conectores de molde, uniformidad de ritmo y guiones `—`) y `clean_ai_prose` en `core/anti_ia.py`; añadido botón «Detectar IA» y medidor en `Texto & Anti-IA`.
- Decisiones: separar `BANNED_CANONICAL` (auditoría estricta de documentos) de `NARRATIVE_AI_PHRASES` (detección/limpieza de relatos y prosa general).
- Verificado: 28 tests unitarios OK, 35 comprobaciones `--smoke` OK, compilación `.exe` e instalación en `%LOCALAPPDATA%\Programs\DocuStudio Pro`.
- Próximo paso: probar en la app pegando el cuento de Google y pulsando «Detectar IA» / «Aplicar filtro Anti-IA».
