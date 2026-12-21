# DocuStudio Pro

## 📥 Descarga rápida para Windows (Sin instalar Python ni programas extra)

1. Entra a la **[página de descargas (Releases v1.0.0)](https://github.com)** y haz clic en **DocuStudioPro-Windows.zip**.
2. Haz clic derecho sobre el archivo descargado y selecciona **Extraer todo...**.
3. Abre la carpeta extraída y haz doble clic en **DocuStudio Pro.exe** *(si Windows muestra una alerta de SmartScreen, haz clic en **Más información** → **Ejecutar de todas formas**)*.

---

## 📥 Descarga rápida para Windows (Sin instalar Python ni programas extra)

1. Entra a la **[página de descargas (Releases v1.0.0)](https://github.com)** y haz clic en **DocuStudioPro-Windows.zip**.
2. Haz clic derecho sobre el archivo descargado y selecciona **Extraer todo...**.
3. Abre la carpeta extraída y haz doble clic en **DocuStudio Pro.exe** *(si Windows muestra una alerta de SmartScreen, haz clic en **Más información** → **Ejecutar de todas formas**)*.

---

AplicaciÃ³n de escritorio portable para Windows que crea, edita y exporta documentos ejecutivos editables sin necesitar Office instalado.

Escribes un brief, eliges enfoque, tono y paleta, y la app monta un documento con portada, secciones, tablas, grÃ¡ficos y hojas de cÃ¡lculo. Antes de exportar puedes retocarlo todo en un editor visual. La salida son archivos reales y editables: `.pptx`, `.docx`, `.xlsx` y `.pdf`.

## Arranque rÃ¡pido

Requisitos: Windows 10/11 y [uv](https://docs.astral.sh/uv/) (gestiona Python 3.12 y las dependencias).

```powershell
uv sync
uv run python main.py
```

La app arranca con un documento de ejemplo ya cargado para que puedas ver el editor y exportar sin escribir nada.

Prueba automÃ¡tica (recorre todas las pantallas, genera, edita y exporta a `%TEMP%\docustudio_smoke`):

```powershell
uv run python main.py --smoke
# o bien
$env:DOCUSTUDIO_SMOKE="1"; uv run python main.py
```

Tests unitarios:

```powershell
uv run python -m unittest discover -s tests -v
```

## Instalar como app de escritorio (Windows)

Empaqueta el ejecutable, lo instala en `%LOCALAPPDATA%\Programs\DocuStudio Pro` y crea el acceso directo **DocuStudio Pro** en el Escritorio y en Inicio > Apps:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\build_exe.ps1
.\install.ps1
```

- El icono de la app estÃ¡ en `assets\docustudio.ico` y se incrusta en el `.exe`.
- `bundle_flet_client.py` empaqueta el cliente de escritorio de Flet (`assets\flet-windows.zip`, ignorado por git) dentro del `.exe`, para que la app instalada abra sin descargar nada ni depender de la cachÃ© de desarrollo. Si el zip no existe, `build_exe.ps1` lo genera a partir de `~\.flet\client\`.
- `install.ps1` se puede volver a ejecutar tras cada `build_exe.ps1` para actualizar la copia instalada (cierra la app si estÃ¡ abierta).
- `uninstall.ps1` borra la copia instalada, los accesos directos y los ajustes guardados (`%APPDATA%\DocuStudioPro`).
- Â«Cerrar y Borrar AppÂ» en la versiÃ³n instalada elimina tambiÃ©n el `.exe`, `_internal`, la carpeta instalada y los accesos directos.

## Las cinco pestaÃ±as

| PestaÃ±a | QuÃ© hace |
|---|---|
| **Crear** | Brief (tema, audiencia, objetivo, contexto, autor, empresa, cliente), enfoque (presentaciÃ³n, informe, hoja de cÃ¡lculo o paquete completo), tono, paleta o plantilla propia, nÃºmero de secciones y motor de generaciÃ³n. |
| **Editor** | Tarjetas plegables por secciÃ³n: tÃ­tulo, subtÃ­tulo, viÃ±etas, cuerpo, idea clave, notas del orador, mÃ©tricas, tabla, grÃ¡fico e imagen. Reordenar, duplicar, eliminar, aÃ±adir tipos de secciÃ³n y aplicar el filtro Anti-IA. |
| **Multimedia** | Insertar imÃ¡genes en la secciÃ³n destino desde tres fuentes: extraer de archivos (PDF, PPTX, DOCX, XLSX), buscar fotos en Unsplash o Pexels y generar diagramas con Mermaid. |
| **Excel** | Hojas con rejilla editable, fÃ³rmulas reales, formato de nÃºmero por columna, filas de totales y grÃ¡fico nativo (barras, lÃ­neas, circular o anillos). |
| **Exportar** | Un archivo por formato o el paquete completo de los cinco. Historial de la sesiÃ³n con acceso directo a cada archivo y a su carpeta. |

### Vista previa en vivo

- Las secciones se editan en tarjetas: lo que cambias se refleja en todos los formatos al exportar.
- La rejilla Excel muestra debajo de cada celda el resultado calculado con su formato (`1.200,00 â‚¬`, `35,0 %`â€¦), tambiÃ©n cuando hay error de fÃ³rmula.
- El grÃ¡fico de cada secciÃ³n y de cada hoja tiene vista previa PNG con la paleta del documento.

## GeneraciÃ³n: manual o con IA

- **Manual** (por defecto): monta el documento con plantillas locales adaptadas al tono. No usa internet ni claves.
- **Gemini, OpenAI o Groq**: se envÃ­a solo el brief al proveedor elegido y se pide una respuesta JSON que se normaliza al modelo interno. La clave se pega en la pestaÃ±a Crear; hay enlace directo para conseguir una gratis.

Si un proveedor falla o devuelve algo invÃ¡lido, la app muestra el error y no pierde el documento actual.

## Filtro Anti-IA

Se aplica siempre despuÃ©s de generar (tambiÃ©n en modo manual) y se puede relanzar desde el Editor. Es determinista e idempotente:

- Quita clichÃ©s y relleno (Â«crucialÂ», Â«potenciarÂ», Â«robustoÂ», Â«sinergiaÂ», Â«en el dinÃ¡mico mundo actualÂ», Â«cabe destacarÂ»â€¦).
- Deja una idea por diapositiva y tÃ­tulos orientados a resultados.
- Limita las viÃ±etas a 3 y a 8 palabras cada una.
- Mueve el texto largo a Notas del Orador.
- En el Editor se muestra una auditorÃ­a con los puntos que queden y un botÃ³n para corregirlos.

El registro de cambios de la Ãºltima pasada queda visible en la tarjeta de resultado y en el Editor.

## Tonos y paletas

Tonos: Simple/Directo, Profesional/Ejecutivo, Natural/Conversacional y Persuasivo (Pitch).

Paletas: Ejecutivo Oscuro, Minimalista Editorial, Corporativo Azul y Financiero Verde.

Plantilla propia: carga un `.pptx` o `.docx`. La app conserva estilos, patrones y configuraciÃ³n de pÃ¡gina, vacÃ­a el contenido de ejemplo y deriva la paleta del tema XML de la plantilla para el resto de formatos. El `.pptx`/`.docx` exportado parte de tu plantilla.

## Multimedia

- **Extraer de archivos**: lee PDF, PPTX, DOCX y XLSX en local; saca imÃ¡genes (normalizadas a PNG/JPG en la sesiÃ³n temporal) y tablas. Cada imagen se inserta con un clic en la secciÃ³n destino; cada tabla se inserta como secciÃ³n nueva o se aplica a la secciÃ³n destino.
- **Fotos web**: bÃºsqueda en Unsplash o Pexels (requiere API Key gratuita). Se descargan sin marca de agua y solo se baja la foto grande al insertarla.
- **Mermaid**: ejemplos incluidos y editor de cÃ³digo; el diagrama se renderiza con mermaid.ink y se inserta en la secciÃ³n o como secciÃ³n nueva a pantalla completa. Necesita conexiÃ³n a internet.

Los archivos extraÃ­dos se guardan en la carpeta temporal de la sesiÃ³n y se borran al cerrar.

## Excel: fÃ³rmulas y grÃ¡ficos

Las celdas que empiezan por `=` se exportan como fÃ³rmulas nativas de Excel. La sintaxis es la internacional de Excel (Excel en espaÃ±ol las muestra como SUMA, PROMEDIOâ€¦):

| Elemento | Ejemplos |
|---|---|
| Funciones | `SUM`, `AVERAGE` (o `AVG`), `MIN`, `MAX`, `COUNT`, `IFERROR` |
| Operadores | `+`, `-`, `*`, `/`, `^`, parÃ©ntesis, comparaciones |
| Referencias | `B2`, rangos `B2:B7`, referencias absolutas `$B$2` |
| Ejemplos | `=SUM(B2:B7)`, `=B2*C2`, `=IFERROR(F2/D2,0)`, `=AVERAGE(D2:D7)` |

- Totales: la casilla junto al nÃºmero de fila marca la fila como total (se resalta, queda fuera de los grÃ¡ficos y se exporta con estilo de total).
- Formato por columna: texto, nÃºmero, moneda â‚¬, porcentaje o entero. Se aplica en la vista previa, en Excel como formato nativo y en Word/PDF.
- GrÃ¡ficos: se crean desde la propia hoja, se recalculan con las fÃ³rmulas y se exportan como grÃ¡fico nativo de Excel (en Word/PDF y PowerPoint como imagen).
- Al abrir el `.xlsx`, Excel recalcula todo (`fullCalcOnLoad`).

## Prueba de fÃ³rmulas

Para quien quiera validar la app:

1. Abre la pestaÃ±a Excel y crea una hoja con columnas `Concepto`, `Enero`, `Febrero`, `Total`.
2. Escribe importes en `Enero` y `Febrero`. Marca `Total` en la fila de totales y escribe en su celda de importes `=SUM(B2:C2)`.
3. Comprueba que debajo de la celda aparece el resultado con formato de moneda.
4. Crea un grÃ¡fico con la columna `Total` como serie y elige `Concepto` como eje de categorÃ­as.
5. Exporta el `.xlsx` y Ã¡brelo en Excel: las fÃ³rmulas siguen activas y el grÃ¡fico es nativo.

## Formatos de exportaciÃ³n

| Formato | Contenido |
|---|---|
| `.pptx` | PresentaciÃ³n 16:9 con portada, diseÃ±os variados (viÃ±etas, imagen, mÃ©tricas, tabla, grÃ¡fico, cita, cierre), tablas nativas, grÃ¡ficos nativos y notas del orador. |
| `.docx` | Informe A4 con portada, Ã­ndice, secciones, tablas, mÃ©tricas, imÃ¡genes, grÃ¡ficos y cabecera/pie. |
| `.xlsx` | Libro con una pestaÃ±a por hoja, fÃ³rmulas reales, formatos de nÃºmero, filas de totales, autofiltro, formato condicional y grÃ¡ficos nativos. Si el documento no tiene hojas, crea una hoja Â«ResumenÂ» con el contenido. |
| `.pdf` informe | A4 con portada a color, Ã­ndice, secciones, tablas, grÃ¡ficos e imÃ¡genes. |
| `.pdf` diapositivas | 16:9 con la misma narrativa que el `.pptx`. |

Los `.pptx` y `.docx` se abren y editan en PowerPoint/Word/LibreOffice. Los PDF se generan con ReportLab, sin Office.

## Privacidad

- **API Keys**: viven en memoria (RAM) durante la sesiÃ³n. Solo se guardan en `%APPDATA%\DocuStudioPro\settings.json` si marcas Â«Recordar en este PCÂ»; al desmarcar se borran del disco.
- **Temporales**: todo el material intermedio (imÃ¡genes extraÃ­das, miniaturas, grÃ¡ficos PNG) vive en `%TEMP%\DocuStudioPro\sesion_<id>` y se borra al cerrar la app y al arrancar la siguiente (limpieza de sesiones viejas).
- **Cerrar y Borrar App**: cierra la app, borra la sesiÃ³n temporal y, si estÃ¡s usando el ejecutable empaquetado, lanza un `.bat` en segundo plano que elimina el propio `.exe` y su carpeta `_internal`. En modo desarrollo (`uv run python main.py`) no toca ningÃºn archivo del proyecto.
- Los archivos exportados van a las rutas que elijas y no se borran nunca.

## Datos y limitaciones

- Multimedia adjunta **imÃ¡genes y tablas**, no vÃ­deo ni audio.
- La bÃºsqueda de fotos y Mermaid necesitan internet y claves propias en el caso de Unsplash/Pexels.
- Los grÃ¡ficos de PowerPoint y Excel son nativos y editables; en Word y PDF se insertan como PNG para no depender de Office.
- En la rejilla Excel las funciones disponibles son las de la tabla anterior; cualquier fÃ³rmula mÃ¡s compleja se puede escribir directamente en Excel despuÃ©s de exportar (se conserva el texto tal cual).
- La generaciÃ³n con IA se ha probado en su integraciÃ³n y manejo de errores; el modo manual no necesita red ni claves.

## Estructura del proyecto

```
main.py                  Interfaz Flet (Crear, Editor, Multimedia, Excel, Exportar) y modo smoke
core/models.py           DocumentModel, Section, SheetModel, TableData, ChartSpec, Brief
core/ai_engine.py        GeneraciÃ³n manual/IA, documentos en blanco, hojas por defecto, nombres de archivo
core/anti_ia.py          Filtro determinista y auditorÃ­a anti-IA
core/palettes.py         4 paletas, variante de impresiÃ³n y paleta derivada de plantillas
core/media_extractor.py  ExtracciÃ³n local, Unsplash/Pexels, Mermaid, normalizaciÃ³n de imÃ¡genes
core/formula_eval.py     Evaluador de fÃ³rmulas y formato de valores para la interfaz
core/charts.py           ResoluciÃ³n de datos y render PNG de grÃ¡ficos
core/pptx_builder.py     Exportador .pptx y secciones efectivas compartidas
core/docx_builder.py     Exportador .docx
core/xlsx_builder.py     Exportador .xlsx con fÃ³rmulas y grÃ¡ficos nativos
core/pdf_exporter.py     Exportador PDF (informe A4 y diapositivas 16:9)
core/privacy.py          SesiÃ³n temporal, claves opcionales y autodestrucciÃ³n del .exe
assets/docustudio.ico    Icono de la app (ventana, .exe y accesos directos)
bundle_flet_client.py    Comprime el cliente Flet en assets/flet-windows.zip para incrustarlo
build_exe.ps1            Empaqueta el .exe con PyInstaller (icono y cliente Flet incluidos)
install.ps1              Instala en %LOCALAPPDATA%\Programs y crea accesos directos
uninstall.ps1            Desinstala la copia local, accesos directos y ajustes
ARCHITECTURE.md          Diagramas de arquitectura y flujo
MEMORY.md                Registro breve de cambios del proyecto
```


