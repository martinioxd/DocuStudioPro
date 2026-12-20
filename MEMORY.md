# Memoria del proyecto

- [2026-12-19] App completa: `main.py` (Flet 1.1.4 con Crear, Editor, Multimedia, Excel, Exportar, modo oscuro, FilePicker nativo y modo smoke), núcleo en `core/`, `tests/test_core.py`, `README.md` y `ARCHITECTURE.md`.
- Decisiones: campos con `OutlineInputBorder` por estados (sin APIs obsoletas); fórmulas en sintaxis internacional (`SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `IFERROR`); gráficos nativos en PPTX/XLSX y PNG en DOCX/PDF; claves en RAM salvo «Recordar en este PC»; autodestrucción del `.exe` solo en modo congelado.
- Verificado: `uv run python main.py --smoke` → 32 comprobaciones OK y 0 fallos (5 exportaciones, paquete completo y extractor sobre los archivos generados); `uv run python -m unittest discover -s tests -v` → 26 tests OK.
- Agregado `build_exe.ps1` para empaquetar con PyInstaller (`--onedir --windowed`). Próximo paso: ejecutar el script en el PC del usuario, probar `DocuStudio Pro.exe`, verificar «Cerrar y Borrar App» en modo congelado y probar con claves reales de IA/fotos/Mermaid.
