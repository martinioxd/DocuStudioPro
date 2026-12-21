"""Tests de builders (PPTX, DOCX, XLSX, PDF), paletas y extracción multimedia.

Ejecutar con:
    uv run python -m unittest tests/test_builders.py -v
"""

from __future__ import annotations

import shutil
import tempfile
import unittest
from pathlib import Path

from core import ai_engine, docx_builder, media_extractor, pdf_exporter, pptx_builder, xlsx_builder
from core.models import Brief, ChartSpec, DocumentModel, Section
from core.palettes import PALETTES, get_palette, mix, normalize_hex, palette_from_office_template


def demo_brief(**overrides: object) -> Brief:
    data: dict[str, object] = dict(
        topic="Plataforma de inventarios para pymes",
        audience="dirección general",
        objective="reducir un 30% el tiempo de gestión",
        tone="ejecutivo",
        focus="pack",
        palette="Corporativo Azul",
        num_sections=6,
    )
    data.update(overrides)
    return Brief(**data)  # type: ignore[arg-type]


class PalettesTests(unittest.TestCase):
    def test_cuatro_paletas_y_colores_validos(self) -> None:
        self.assertEqual(len(PALETTES), 4)
        names = {p.name for p in PALETTES}
        self.assertEqual(names, {"Ejecutivo Oscuro", "Minimalista Editorial", "Corporativo Azul", "Financiero Verde"})
        for pal in PALETTES:
            for color in (pal.bg, pal.surface, pal.primary, pal.accent, pal.text, *pal.chart_colors):
                self.assertRegex(normalize_hex(color), r"^#[0-9A-F]{6}$")
        self.assertEqual(get_palette("no existe").name, "Corporativo Azul")
        self.assertRegex(mix("#000000", "#FFFFFF", 0.5), r"^#[0-9A-F]{6}$")


class BuildersAndMediaTests(unittest.TestCase):
    tmp: Path

    @classmethod
    def setUpClass(cls) -> None:
        cls.tmp = Path(tempfile.mkdtemp(prefix="docustudio_tests_"))
        cls.session = cls.tmp / "sesion"
        cls.session.mkdir(parents=True, exist_ok=True)

        doc = ai_engine.generate(demo_brief())
        ai_engine.apply_anti_ia(doc)
        pal = get_palette("Corporativo Azul")

        # Imagen de prueba para secciones
        from PIL import Image as PILImage

        sample = cls.tmp / "sample.png"
        PILImage.new("RGB", (640, 400), normalize_hex(pal.primary)).save(sample)
        cls.sample_png = sample
        target = next(s for s in doc.sections if s.kind == "content")
        target.image = str(sample)
        target.image_caption = "Equipo de operaciones"

        # Asegurar una sección de gráfico con datos
        doc.sections.insert(
            len(doc.sections) - 1,
            Section(
                kind="chart",
                layout="chart",
                title="Ingresos por trimestre",
                chart=ChartSpec(
                    chart_type="bar",
                    title="Ingresos por trimestre",
                    categories=["T1", "T2", "T3", "T4"],
                    series=[{"name": "2026", "values": [120, 140, 160, 180]}],
                ).normalized(),
                callout="El crecimiento se concentra en el segundo semestre.",
            ).normalized(),
        )
        cls.doc = doc.normalized()

        cls.pptx_path = cls.tmp / "demo.pptx"
        cls.docx_path = cls.tmp / "demo.docx"
        cls.xlsx_path = cls.tmp / "demo.xlsx"
        cls.pdf_report = cls.tmp / "demo_informe.pdf"
        cls.pdf_slides = cls.tmp / "demo_diapositivas.pdf"
        pptx_builder.build_pptx(cls.doc, str(cls.pptx_path), cls.session)
        docx_builder.build_docx(cls.doc, str(cls.docx_path), cls.session)
        xlsx_builder.build_xlsx(cls.doc, str(cls.xlsx_path))
        pdf_exporter.export_pdf(cls.doc, str(cls.pdf_report), mode="report", session_dir=cls.session)
        pdf_exporter.export_pdf(cls.doc, str(cls.pdf_slides), mode="slides", session_dir=cls.session)

    @classmethod
    def tearDownClass(cls) -> None:
        shutil.rmtree(cls.tmp, ignore_errors=True)

    # -- builders -----------------------------------------------------------

    def test_integracion_exportacion_cuatro_formatos(self) -> None:
        doc = ai_engine.generate(demo_brief(focus="pack", num_sections=5))
        ai_engine.apply_anti_ia(doc)
        with tempfile.TemporaryDirectory(prefix="docustudio_int_") as tmpdir:
            out_dir = Path(tmpdir)
            session_dir = out_dir / "session"
            session_dir.mkdir(parents=True, exist_ok=True)

            pptx_out = out_dir / "integracion.pptx"
            docx_out = out_dir / "integracion.docx"
            xlsx_out = out_dir / "integracion.xlsx"
            pdf_out = out_dir / "integracion.pdf"

            pptx_builder.build_pptx(doc, str(pptx_out), session_dir)
            docx_builder.build_docx(doc, str(docx_out), session_dir)
            xlsx_builder.build_xlsx(doc, str(xlsx_out))
            pdf_exporter.export_pdf(doc, str(pdf_out), mode="report", session_dir=session_dir)

            for exported in (pptx_out, docx_out, xlsx_out, pdf_out):
                self.assertTrue(exported.exists(), f"No existe {exported}")
                self.assertGreater(exported.stat().st_size, 0, f"Archivo vacío {exported}")

    def test_exportaciones_existen(self) -> None:
        for path in (self.pptx_path, self.docx_path, self.xlsx_path, self.pdf_report, self.pdf_slides):
            self.assertTrue(path.exists(), str(path))
            self.assertGreater(path.stat().st_size, 2000, str(path))

    def test_pptx_valido(self) -> None:
        from pptx import Presentation
        from pptx.util import Inches

        prs = Presentation(str(self.pptx_path))
        expected = len(pptx_builder.effective_sections(self.doc))
        self.assertEqual(len(prs.slides), expected)
        self.assertAlmostEqual(prs.slide_width, Inches(13.333), places=1)
        self.assertAlmostEqual(prs.slide_height, Inches(7.5), places=1)

    def test_docx_valido(self) -> None:
        from docx import Document as DocxDocument

        d = DocxDocument(str(self.docx_path))
        self.assertGreater(len(d.paragraphs), 10)
        self.assertGreaterEqual(len(d.tables), 2)
        self.assertGreaterEqual(len(d.inline_shapes), 1)

    def test_xlsx_valido_con_formulas_y_grafico(self) -> None:
        from openpyxl import load_workbook

        wb = load_workbook(str(self.xlsx_path))
        self.assertIn("Modelo", wb.sheetnames)
        ws = wb["Modelo"]
        self.assertEqual(ws.freeze_panes, "A2")
        self.assertGreaterEqual(len(ws._charts), 1)
        formulas = [c.coordinate for row in ws.iter_rows() for c in row if c.data_type == "f"]
        self.assertTrue(formulas)
        self.assertTrue(wb.calculation.fullCalcOnLoad)

    def test_pdf_paginas(self) -> None:
        try:
            import pymupdf as fitz  # type: ignore
        except Exception:  # pragma: no cover
            import fitz  # type: ignore

        for path, minimum in ((self.pdf_report, 3), (self.pdf_slides, 4)):
            with fitz.open(str(path)) as pdf:
                self.assertGreaterEqual(pdf.page_count, minimum, path.name)

    def test_xlsx_sin_hojas_crea_resumen(self) -> None:
        from openpyxl import load_workbook

        doc = DocumentModel(
            title="Propuesta breve",
            sections=[Section(kind="content", title="Resumen ejecutivo", bullets=["Ingresos previstos 120 mil euros"])],
            sheets=[],
        )
        out = self.tmp / "sin_hojas.xlsx"
        xlsx_builder.build_xlsx(doc, str(out))
        wb = load_workbook(str(out))
        self.assertIn("Resumen", wb.sheetnames)

    def test_documento_vacio_exporta(self) -> None:
        empty = DocumentModel(title="Vacío")
        for fmt in ("pptx", "docx", "xlsx"):
            out = self.tmp / f"vacio.{fmt}"
            if fmt == "pptx":
                pptx_builder.build_pptx(empty, str(out), self.session)
            elif fmt == "docx":
                docx_builder.build_docx(empty, str(out), self.session)
            else:
                xlsx_builder.build_xlsx(empty, str(out))
            self.assertGreater(out.stat().st_size, 500, fmt)
        rep = self.tmp / "vacio_informe.pdf"
        sli = self.tmp / "vacio_diapositivas.pdf"
        pdf_exporter.export_pdf(empty, str(rep), mode="report", session_dir=self.session)
        pdf_exporter.export_pdf(empty, str(sli), mode="slides", session_dir=self.session)
        self.assertGreater(rep.stat().st_size, 500)
        self.assertGreater(sli.stat().st_size, 500)

    def test_plantilla_pptx_y_docx(self) -> None:
        derived = palette_from_office_template(self.pptx_path)
        self.assertIsNotNone(derived)
        assert derived is not None
        self.assertRegex(normalize_hex(derived.primary), r"^#[0-9A-F]{6}$")
        for path, kind in ((self.pptx_path, "pptx"), (self.docx_path, "docx")):
            doc = DocumentModel(
                title="Documento con plantilla",
                template_path=str(path),
                template_kind=kind,
                sections=[Section(kind="content", title="Sección con plantilla", bullets=["Una idea clara"])],
                sheets=[],
            )
            out_pptx = self.tmp / f"tpl_{kind}.pptx"
            out_docx = self.tmp / f"tpl_{kind}.docx"
            pptx_builder.build_pptx(doc, str(out_pptx), self.session)
            docx_builder.build_docx(doc, str(out_docx), self.session)
            self.assertGreater(out_pptx.stat().st_size, 5000)
            self.assertGreater(out_docx.stat().st_size, 5000)

    # -- media_extractor ----------------------------------------------------

    def test_extraer_de_cada_formato(self) -> None:
        for path in (self.pptx_path, self.docx_path, self.xlsx_path, self.pdf_report):
            result = media_extractor.extract_from_file(str(path), self.session)
            self.assertTrue(result.images or result.tables or result.warnings, path.name)
            for img in result.images:
                self.assertTrue(Path(img.path).exists(), img.path)
                self.assertIn(str(self.session), img.path)
            for table in result.tables:
                self.assertTrue(table.table.headers)
                self.assertTrue(table.preview_text())
        pptx_res = media_extractor.extract_from_file(str(self.pptx_path), self.session)
        self.assertGreaterEqual(len(pptx_res.tables), 2)
        pdf_res = media_extractor.extract_from_file(str(self.pdf_report), self.session)
        self.assertGreaterEqual(len(pdf_res.images), 1)
        self.assertGreaterEqual(len(pdf_res.tables), 1)

    def test_extraer_errores(self) -> None:
        txt = self.tmp / "notas.txt"
        txt.write_text("hola", encoding="utf-8")
        with self.assertRaises(media_extractor.MediaError):
            media_extractor.extract_from_file(str(txt), self.session)
        with self.assertRaises(media_extractor.MediaError):
            media_extractor.extract_from_file(str(self.tmp / "no_existe.pdf"), self.session)

    def test_importar_imagen_y_vista_previa(self) -> None:
        imported = media_extractor.import_local_image(str(self.sample_png), self.session)
        self.assertTrue(Path(imported).exists())
        self.assertIn(str(self.session), imported)
        uri = media_extractor.make_preview_data_uri(imported)
        self.assertTrue(uri.startswith("data:image/"))
        self.assertIn("base64,", uri)
        bad = self.tmp / "falso.png"
        bad.write_text("esto no es una imagen", encoding="utf-8")
        with self.assertRaises(media_extractor.MediaError):
            media_extractor.import_local_image(str(bad), self.session)

    def test_mermaid_limpieza_y_ejemplos(self) -> None:
        self.assertIn("Flujo", media_extractor.MERMAID_EXAMPLES)
        cleaned = media_extractor.clean_mermaid_code("```mermaid\nflowchart LR; A --> B\n```\n")
        self.assertEqual(cleaned, "flowchart LR; A --> B")
        for key, code in media_extractor.MERMAID_EXAMPLES.items():
            self.assertTrue(media_extractor.clean_mermaid_code(code), key)
        with self.assertRaises(media_extractor.MediaError):
            media_extractor.search_photos("unsplash", "oficina", api_key="", session_dir=self.session)
        with self.assertRaises(media_extractor.MediaError):
            media_extractor.render_mermaid("", self.tmp / "vacio.png")


if __name__ == "__main__":
    unittest.main(verbosity=2)
