# DocuStudio Pro · Arquitectura

Aplicación de escritorio portable para Windows (Python 3.12 + Flet) que crea documentos ejecutivos editables y los exporta a `.pptx`, `.docx`, `.xlsx` y `.pdf` sin necesitar Office instalado.

## Visión general

```mermaid
flowchart TD
    U["Usuario"] --> UI["main.py · Interfaz Flet<br/>(sidebar, modo claro/oscuro, tarjetas editables, FilePicker nativo)"]

    UI -->|"Brief + tono + paleta + plantilla"| AI["core/ai_engine.py"]
    AI -->|"Manual sin API"| PLANT["Plantillas locales por tono"]
    AI -->|"Gemini / OpenAI / Groq"| LLM["API externa (solo si hay API Key en RAM)"]
    PLANT --> DOC["core/models.py · DocumentModel<br/>(secciones + hojas + meta)"]
    LLM --> DOC

    DOC --> FILTER["core/anti_ia.py<br/>clichés fuera · 1 idea por slide<br/>títulos a resultados · 3 bullets x 8 palabras<br/>explicaciones a Notas del Orador"]
    FILTER --> DOC

    UI -->|"Adjuntar imagen local"| MEDIA["core/media_extractor.py"]
    UI -->|"Extraer de PDF/PPTX/DOCX/XLSX"| MEDIA
    UI -->|"Buscar en Unsplash / Pexels"| MEDIA
    UI -->|"Código Mermaid"| INK["mermaid.ink"] --> MEDIA
    MEDIA -->|"Imágenes normalizadas + tablas"| DOC

    DOC --> EDIT["Editor visual en vivo<br/>(títulos, bullets, celdas Excel, orden, imágenes)"]
    EDIT --> DOC

    DOC --> B1["core/pptx_builder.py<br/>16:9 · layouts variados · notas del orador"]
    DOC --> B2["core/docx_builder.py<br/>portada · tablas · callouts"]
    DOC --> B3["core/xlsx_builder.py<br/>fórmulas reales · moneda/porcentaje · gráficos nativos"]
    DOC --> B4["core/pdf_exporter.py<br/>informe A4 + diapositivas 16:9"]

    B1 --> P1[".pptx"]
    B2 --> P2[".docx"]
    B3 --> P3[".xlsx"]
    B4 --> P4[".pdf"]

    PAL["core/palettes.py<br/>4 paletas + paleta derivada de plantilla"] --> FILTER
    PAL --> B1
    PAL --> B2
    PAL --> B3
    PAL --> B4
    CH["core/charts.py + formula_eval.py<br/>motor de fórmulas y gráficos PNG"] --> B2
    CH --> B4
    CH --> UI

    PRIV["core/privacy.py<br/>temporales en tempfile · limpieza al salir<br/>API Keys solo en RAM · autodestrucción del .exe"] --> UI
    PRIV --> MEDIA
```

## Flujo de datos

```mermaid
sequenceDiagram
    actor Persona
    participant UI as main.py (Flet)
    participant AI as ai_engine + anti_ia
    participant Media as media_extractor
    participant Build as builders (pptx/docx/xlsx/pdf)
    participant Tmp as %TEMP%/DocuStudioPro/sesion_*

    Persona->>UI: Escribe brief, elige tono, paleta y motor
    UI->>AI: Brief (tema, audiencia, objetivo, contexto)
    alt Motor manual
        AI->>AI: Estructura local adaptada al tono
    else Gemini / OpenAI / Groq
        AI->>AI: Petición JSON con reglas anti-IA
    end
    AI->>AI: apply_anti_ia(doc) y registro de cambios
    AI-->>UI: DocumentModel editable
    Persona->>UI: Edita tarjetas, celdas y orden
    Persona->>UI: Adjunta imágenes / extrae de trabajos antiguos / busca fotos / Mermaid
    UI->>Media: Archivo o consulta
    Media->>Tmp: Guarda copias normalizadas (PNG/JPG)
    Media-->>UI: Galería de imágenes y tablas
    Persona->>UI: Exportar
    UI->>Tmp: Gráficos PNG temporales (docx/pdf)
    UI->>Build: DocumentModel + paleta + ruta elegida con FilePicker
    Build-->>Persona: .pptx / .docx / .xlsx / .pdf
    Persona->>UI: Cerrar y Borrar App
    UI->>Tmp: rmtree de la sesión
    UI->>UI: Script .bat en segundo plano borra el .exe (modo congelado)
```

## Módulos

| Archivo | Responsabilidad |
|---|---|
| `main.py` | Interfaz Flet 1.x: sidebar, navegación (Crear, Editor, Multimedia, Excel, Exportar), modo claro/oscuro, FilePicker nativo, estado en memoria y orquestación. |
| `core/models.py` | Modelo único: `DocumentModel`, `Section`, `SheetModel`, `TableData`, `ChartSpec`, `Brief`. Serialización a/desde dict. |
| `core/palettes.py` | 4 paletas visuales, variante de impresión para DOCX/PDF y extracción de paleta desde plantillas `.pptx`/`.docx`. |
| `core/anti_ia.py` | Limpieza de clichés, títulos orientados a resultados, 3 bullets de 8 palabras máximo y volcado de explicaciones a Notas del Orador. |
| `core/ai_engine.py` | Generación con Gemini, OpenAI, Groq o modo manual local. Normaliza la respuesta al modelo interno. |
| `core/media_extractor.py` | Extracción de imágenes/tablas (PDF, PPTX, DOCX, XLSX), búsqueda Unsplash/Pexels, diagramas Mermaid Ink, importación local normalizada. |
| `core/formula_eval.py` | Evaluador seguro de fórmulas (`SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `IFERROR`, aritmética y referencias) para vistas previas. |
| `core/charts.py` | Resolución de datos de gráficos y render PNG con matplotlib (usado en Word, PDF y vista previa). |
| `core/pptx_builder.py` | Presentaciones 16:9 con portada, layouts variados (bullets, imagen, métricas, tabla, gráfico, cita, cierre) y notas del orador. |
| `core/docx_builder.py` | Informes con portada, índice, tablas estilizadas, callouts, métricas, imágenes y pie de página. |
| `core/xlsx_builder.py` | Libro Excel con fórmulas reales, formatos moneda/porcentaje/entero, filas de totales y gráficos nativos. |
| `core/pdf_exporter.py` | PDF con ReportLab: informe A4 + diapositivas 16:9, sin Office. |
| `core/privacy.py` | Carpeta temporal de sesión, limpieza automática, almacenamiento opcional de claves y script de autodestrucción. |
| `tests/test_core.py` | Pruebas automáticas del núcleo: anti-IA, fórmulas, paletas, builders (5 formatos), extractor local y privacidad. |
| `assets/docustudio.ico` | Icono de la app: se incrusta en el `.exe` y lo usan los accesos directos. |
| `bundle_flet_client.py` | Comprime el cliente de escritorio de Flet (`~\.flet\client\flet-desktop-full-*`) en `assets\flet-windows.zip`; el spec lo incrusta en `_internal\flet_desktop\app` y `collect_data_files('flet')` añade los JSON de iconos. |
| `build_exe.ps1` / `install.ps1` / `uninstall.ps1` | Empaquetado con PyInstaller, instalación en `%LOCALAPPDATA%\Programs\DocuStudio Pro` con accesos directos en Escritorio e Inicio, y desinstalación. |

Prueba de extremo a extremo de la interfaz: `uv run python main.py --smoke` (o `DOCUSTUDIO_SMOKE=1`) recorre las cinco pestañas en claro y oscuro, genera, edita, exporta los cinco formatos y el paquete a `%TEMP%\docustudio_smoke`, pasa el extractor sobre los archivos generados y cierra la ventana.

## Decisiones técnicas

- **Un solo modelo, cuatro salidas.** `DocumentModel` contiene narrativa (`sections`) y datos (`sheets`). Cualquier proyecto puede exportarse a los cuatro formatos; los builders degradan con elegancia si falta una parte.
- **Anti-IA determinista.** El filtro se aplica siempre después de generar (también en modo manual) y puede relanzarse desde el editor. No depende del proveedor.
- **Fórmulas como texto en la rejilla.** Las celdas que empiezan por `=` se escriben como fórmulas nativas en Excel. El evaluador propio solo sirve para vistas previas y gráficos PNG.
- **Gráficos nativos donde se puede.** Excel y PowerPoint usan gráficos nativos editables; Word y PDF insertan PNG renderizados con matplotlib. `wb.calculation.fullCalcOnLoad = True` fuerza recálculo al abrir Excel.
- **Privacidad por diseño.** Las claves viven en un diccionario en RAM. Solo se escriben en `%APPDATA%/DocuStudioPro/settings.json` si la persona marca "Recordar en este PC". Todo material intermedio vive en `tempfile.gettempdir()/DocuStudioPro/sesion_<id>` y se borra al salir (`atexit` + `on_close`).
- **Autodestrucción segura.** Solo actúa en el ejecutable congelado (`sys.frozen`): crea un `.bat` en `%TEMP%`, espera a que el proceso libere el `.exe`, lo borra y elimina `_internal` si existe. En modo desarrollo nunca toca el código fuente.
- **Plantillas.** `.pptx`/`.docx` propias: se vacía el contenido de ejemplo, se conservan estilos, patrones, tema y configuración de página; en PowerPoint la paleta se deriva del tema de la plantilla.
