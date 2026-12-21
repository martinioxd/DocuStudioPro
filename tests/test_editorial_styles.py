"""Tests para los 8 Estilos Editoriales Profesionales y su exportación real."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from core import docx_builder, pdf_exporter, pptx_builder
from core.markdown_parser import parse_universal_input
from core.models import Brief
from core.palettes import (
    EDITORIAL_STYLES,
    get_palette,
    get_style,
    normalize_hex,
    print_palette,
)


EXPECTED_STYLE_NAMES = [
    "Informe Técnico / Ing. Informática",
    "Pitch / Defensa de Proyecto",
    "Académico / Universidad",
    "Avance de Proyecto / Sprint",
    "Ejecutivo / Corporativo",
    "Financiero / Presupuesto",
    "Editorial / Caso de Estudio",
    "Minimalista Blanco",
]


SAMPLE_MD = """# Sistema de Monitoreo Distribuido

## Arquitectura del Backend
- API REST en FastAPI con validacion estricta
- Cola de eventos local en SQLite WAL

> Latencia promedio inferior a 25 ms en pruebas de carga.

```python
def health_check() -> dict[str, str]:
    return {"status": "ok", "mode": "offline"}
```

## Metricas de Desempeno
| Componente | Latencia | Uso RAM |
| --- | --- | --- |
| Ingesta | 14 ms | 64 MB |
| Motor PDF | 180 ms | 92 MB |
| Total | 194 ms | 156 MB |
"""


class EditorialStylesTests(unittest.TestCase):
    def test_ocho_estilos_en_orden_y_colores_validos(self) -> None:
        self.assertEqual(len(EDITORIAL_STYLES), 8)
        self.assertEqual([s.name for s in EDITORIAL_STYLES], EXPECTED_STYLE_NAMES)
        for style in EDITORIAL_STYLES:
            pal = get_palette(style.name)
            self.assertEqual(pal.name, style.name)
            self.assertEqual(get_style(style.key).name, style.name)
            for c in (pal.bg, pal.surface, pal.primary, pal.accent, pal.text, *pal.chart_colors):
                self.assertRegex(normalize_hex(c), r"^#[0-9A-F]{6}$")
            p_print = print_palette(pal)
            self.assertFalse(p_print.is_dark)
            self.assertEqual(normalize_hex(p_print.bg), "#FFFFFF")

    def test_exportacion_real_con_los_ocho_estilos(self) -> None:
        with tempfile.TemporaryDirectory(prefix="docustudio_styles_") as tmpdir:
            tmp = Path(tmpdir)
            session = tmp / "session"
            session.mkdir(parents=True, exist_ok=True)

            for idx, style in enumerate(EDITORIAL_STYLES):
                doc = parse_universal_input(SAMPLE_MD, Brief(palette=style.name))
                doc.author = "Equipo Ingenieria"
                doc.company = "DocuStudio Lab"

                out_pptx = tmp / f"s_{idx}.pptx"
                out_docx = tmp / f"s_{idx}.docx"
                out_rep = tmp / f"s_{idx}_rep.pdf"
                out_sli = tmp / f"s_{idx}_sli.pdf"

                pptx_builder.build_pptx(doc, str(out_pptx), session)
                docx_builder.build_docx(doc, str(out_docx), session)
                pdf_exporter.export_pdf(doc, str(out_rep), mode="report", session_dir=session)
                pdf_exporter.export_pdf(doc, str(out_sli), mode="slides", session_dir=session)

                for f in (out_pptx, out_docx, out_rep, out_sli):
                    self.assertTrue(f.exists(), f"{style.name}: falta {f.name}")
                    self.assertGreater(f.stat().st_size, 2000, f"{style.name}: {f.name} muy pequeno")

    def test_informe_tecnico_numera_secciones_y_conserva_codigo(self) -> None:
        doc = parse_universal_input(SAMPLE_MD, Brief(palette="Informe Técnico / Ing. Informática"))
        with tempfile.TemporaryDirectory(prefix="docustudio_tech_") as tmpdir:
            tmp = Path(tmpdir)
            out_docx = tmp / "tech.docx"
            out_rep = tmp / "tech.pdf"
            docx_builder.build_docx(doc, str(out_docx), tmp)
            pdf_exporter.export_pdf(doc, str(out_rep), mode="report", session_dir=tmp)

            from docx import Document as DocxDocument

            d = DocxDocument(str(out_docx))
            all_text = "\n".join(
                [p.text for p in d.paragraphs]
                + [c.text for t in d.tables for r in t.rows for c in r.cells]
            )
            self.assertIn("1. Arquitectura del Backend", all_text)
            self.assertIn("def health_check", all_text)

            try:
                import pymupdf as fitz  # type: ignore
            except Exception:  # pragma: no cover
                import fitz  # type: ignore

            with fitz.open(str(out_rep)) as pdf:
                pdf_text = "\n".join(page.get_text("text") for page in pdf)
                self.assertIn("1. Arquitectura del Backend", pdf_text)
                self.assertIn("health_check", pdf_text)
