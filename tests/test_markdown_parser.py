"""Tests para Entrada Universal Flexible 100% local (texto libre, Markdown, JSON y archivos)."""

from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from core import ai_engine
from core.markdown_parser import (
    detect_input_format,
    extract_text_from_file,
    parse_universal_input,
)
from core.models import Brief


class MarkdownParserTests(unittest.TestCase):
    def test_detect_input_format(self) -> None:
        self.assertEqual(detect_input_format('{"title": "Hola", "sections": []}'), "json")
        self.assertEqual(detect_input_format("# Titulo\n\n## Seccion\n- item"), "markdown")
        self.assertEqual(detect_input_format("Hoy revisamos los avances del servidor."), "text")

    def test_texto_libre_respeta_contenido_sin_relleno(self) -> None:
        raw = (
            "Migracion de base de datos PostgreSQL\n\n"
            "El servidor actual presenta latencia de 420 ms en horas punta. "
            "Se propone migrar a instancias NVMe con replicacion sincrona.\n\n"
            "El presupuesto estimado es de 1.200 USD mensuales y la ventana de corte sera el domingo."
        )
        doc = parse_universal_input(raw, Brief(palette="Informe Técnico / Ing. Informática"))
        self.assertEqual(doc.provider, "manual")
        self.assertGreaterEqual(len(doc.sections), 2)
        combined = " ".join(
            [doc.title]
            + [s.title + " " + s.body + " " + " ".join(s.bullets) for s in doc.sections]
        )
        self.assertIn("420 ms", combined)
        self.assertIn("NVMe", combined)
        self.assertIn("1.200 USD", combined)
        # No debe inventar relleno corporativo
        self.assertNotIn("sinergia", combined.lower())
        self.assertNotIn("mundo actual", combined.lower())

    def test_markdown_con_tablas_citas_y_bloques_de_codigo(self) -> None:
        md = """# Arquitectura del Sistema de Telemetria

## Resumen de Componentes
- Ingesta mediante MQTT sobre TLS
- Procesamiento en tiempo real con Python
* Almacenamiento en TimescaleDB

> La latencia p99 bajo carga nominal se mantiene por debajo de 45 ms.

## Configuracion del Servicio
```python
def conectar_broker(host: str, port: int = 8883):
    return {"host": host, "tls": True, "port": port}
```

## Comparativa de Rendimiento
| Motor | Latencia p95 | Memoria |
| --- | --- | --- |
| Redis | 12 ms | 256 MB |
| SQLite | 38 ms | 48 MB |
"""
        doc = parse_universal_input(md, Brief(palette="Informe Técnico / Ing. Informática"))
        self.assertEqual(doc.title, "Arquitectura del Sistema de Telemetria")
        self.assertEqual(len(doc.sections), 3)

        sec0 = doc.sections[0]
        self.assertEqual(sec0.title, "Resumen de Componentes")
        self.assertEqual(len(sec0.bullets), 3)
        self.assertIn("45 ms", sec0.callout)

        sec1 = doc.sections[1]
        self.assertEqual(sec1.title, "Configuracion del Servicio")
        self.assertIn("def conectar_broker", sec1.code)
        self.assertEqual(sec1.code_lang, "python")

        sec2 = doc.sections[2]
        self.assertIsNotNone(sec2.table)
        assert sec2.table is not None
        self.assertEqual(sec2.table.headers, ["Motor", "Latencia p95", "Memoria"])
        self.assertEqual(len(sec2.table.rows), 2)

    def test_json_compatible_con_esquema(self) -> None:
        payload = {
            "title": "Plan de Despliegue Q4",
            "subtitle": "Infraestructura local",
            "sections": [
                {
                    "kind": "metrics",
                    "title": "Indicadores Clave",
                    "metrics": [
                        {"value": "99.95%", "label": "Disponibilidad"},
                        {"value": "18 ms", "label": "Latencia"},
                    ],
                },
                {
                    "kind": "content",
                    "title": "Script de Verificacion",
                    "code": "uv run python -m unittest discover -s tests",
                    "code_lang": "bash",
                },
            ],
        }
        doc = parse_universal_input(json.dumps(payload), Brief(palette="Pitch / Defensa de Proyecto"))
        self.assertEqual(doc.title, "Plan de Despliegue Q4")
        self.assertEqual(len(doc.sections), 2)
        self.assertEqual(doc.sections[0].kind, "metrics")
        self.assertEqual(len(doc.sections[0].metrics), 2)
        self.assertIn("unittest", doc.sections[1].code)

    def test_extraer_archivos_locales_md_txt_json_docx_pdf(self) -> None:
        with tempfile.TemporaryDirectory(prefix="docustudio_up_") as tmpdir:
            tmp = Path(tmpdir)

            md_file = tmp / "notas.md"
            md_file.write_text("# Titulo MD\n\n## Punto\n- Uno", encoding="utf-8")
            self.assertIn("# Titulo MD", extract_text_from_file(md_file))

            txt_file = tmp / "apuntes.txt"
            txt_file.write_text("Apunte directo de clase.", encoding="utf-8")
            self.assertIn("Apunte directo", extract_text_from_file(txt_file))

            json_file = tmp / "datos.json"
            json_file.write_text('{"title": "JSON File"}', encoding="utf-8")
            self.assertIn("JSON File", extract_text_from_file(json_file))

            # DOCX real
            from docx import Document as DocxDocument

            docx_file = tmp / "informe.docx"
            d = DocxDocument()
            d.add_heading("Informe Local", level=1)
            d.add_paragraph("Contenido extraido de Word.")
            d.save(str(docx_file))
            docx_text = extract_text_from_file(docx_file)
            self.assertIn("Informe Local", docx_text)
            self.assertIn("Contenido extraido de Word.", docx_text)

            # PDF real
            from reportlab.pdfgen import canvas

            pdf_file = tmp / "documento.pdf"
            c = canvas.Canvas(str(pdf_file))
            c.drawString(72, 720, "Texto extraido de PDF local")
            c.save()
            pdf_text = extract_text_from_file(pdf_file)
            self.assertIn("Texto extraido de PDF local", pdf_text)

    def test_ai_engine_generate_from_input_y_plantilla_json(self) -> None:
        tpl = ai_engine.json_template_example()
        data = json.loads(tpl)
        self.assertIn("title", data)
        self.assertIn("sections", data)

        doc = ai_engine.generate_from_input(
            "# Demo Offline\n\n## Objetivo\n- Funcionar sin internet",
            Brief(palette="Informe Técnico / Ing. Informática"),
        )
        self.assertEqual(doc.title, "Demo Offline")
        self.assertEqual(doc.provider, "manual")
