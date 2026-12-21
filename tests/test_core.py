"""Tests del núcleo de DocuStudio Pro (sin interfaz ni llamadas a internet).

Ejecutar con:
    uv run python -m unittest discover -s tests -v
"""

from __future__ import annotations

import os
import shutil
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from core import ai_engine, anti_ia, docx_builder, media_extractor, pdf_exporter, pptx_builder, privacy, xlsx_builder
from core.formula_eval import cell_display, col_to_index, evaluate_sheet, index_to_col
from core.models import Brief, ChartSpec, DocumentModel, Section, SheetModel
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


class AntiIATests(unittest.TestCase):
    def test_clean_text_quita_cliches(self) -> None:
        dirty = "Es crucial potenciar sinergias robustas en el dinámico mundo actual"
        cleaned = anti_ia.clean_text(dirty)
        self.assertTrue(cleaned)
        self.assertEqual(anti_ia.find_banned(cleaned), [])
        for term in ("crucial", "potenciar", "robustas", "sinergias"):
            self.assertNotIn(term, cleaned.lower())

    def test_apply_anti_ia_es_idempotente_y_deja_auditoria_limpia(self) -> None:
        doc = ai_engine.generate(demo_brief())
        section = next(s for s in doc.sections if s.kind == "content")
        section.title = "Es crucial potenciar sinergias robustas"
        section.bullets = [
            "Esta es una viñeta larguísima con muchísimas palabras que nadie va a leer en una diapositiva jamás de los jamases",
            "Segunda idea",
            "Tercera idea",
            "Cuarta idea sobrante",
            "Quinta idea sobrante",
        ]
        first = ai_engine.apply_anti_ia(doc)
        self.assertTrue(first)
        self.assertEqual(anti_ia.find_banned(section.title), [])
        self.assertLessEqual(len(section.bullets), anti_ia.MAX_BULLETS)
        for bullet in section.bullets:
            self.assertLessEqual(len(bullet.split()), anti_ia.MAX_BULLET_WORDS)
        second = ai_engine.apply_anti_ia(doc)
        self.assertEqual(second, [])
        self.assertEqual(anti_ia.audit_document(doc), [])

    def test_documento_manual_sale_limpio(self) -> None:
        for tone in ("simple", "ejecutivo", "natural", "persuasivo"):
            doc = ai_engine.generate(demo_brief(tone=tone, num_sections=5))
            self.assertGreaterEqual(len(doc.sections), 3)
            self.assertEqual(anti_ia.audit_document(doc), [], f"tono {tone}")

    def test_process_free_text_modos(self) -> None:
        raw = (
            "En el dinámico mundo actual, es crucial potenciar nuestras sinergias "
            "para llevar el proyecto al siguiente nivel.\n\n"
            "Cabe destacar que una plataforma robusta reduce costes un 25% y "
            "acelera las entregas al cliente en menos de 48 horas."
        )
        res_clean = anti_ia.process_free_text(raw, mode="clean")
        self.assertTrue(res_clean["detected_cliches"])
        self.assertEqual(res_clean["remaining_issues"], [])
        self.assertTrue(res_clean["changes"])
        self.assertIn("25%", res_clean["cleaned_text"])

        res_exec = anti_ia.process_free_text(raw, mode="executive")
        self.assertLessEqual(len(res_exec["bullets"]), anti_ia.MAX_BULLETS)
        self.assertEqual(res_exec["remaining_issues"], [])
        for b in res_exec["bullets"]:
            self.assertLessEqual(len(b.split()), anti_ia.MAX_BULLET_WORDS)

        res_sum = anti_ia.process_free_text(raw, mode="summary")
        self.assertTrue(res_sum["title"])
        self.assertEqual(res_sum["remaining_issues"], [])

    def test_detector_ia_en_cuento(self) -> None:
        story = (
            "Había una vez, en un pequeño pueblo, una joven que miraba el cielo bajo un cielo estrellado. "
            "Sin dudarlo, siguió el misterioso resplandor que susurraba su nombre en lo más profundo del bosque. "
            "Con el paso del tiempo, su corazón latía con fuerza y sus ojos brillaron al descubrir una valiosa lección. "
            "Y así fue como entendió el verdadero significado de la amistad."
        )
        sig = anti_ia.analyze_ai_signals(story)
        self.assertGreaterEqual(sig["score"], 55)
        self.assertEqual(sig["level"], "Alto")
        self.assertTrue(sig["detected_cliches"])

        res = anti_ia.process_free_text(story, mode="clean")
        self.assertLess(res["signals_after"]["score"], sig["score"])
        self.assertEqual(res["remaining_issues"], [])


class FormulaTests(unittest.TestCase):
    def test_referencias_y_funciones(self) -> None:
        self.assertEqual(index_to_col(0), "A")
        self.assertEqual(index_to_col(1), "B")
        self.assertEqual(index_to_col(26), "AA")
        self.assertEqual(col_to_index("AA"), 26)

        sheet = SheetModel(
            name="T",
            headers=["Concepto", "Enero", "Febrero", "Total"],
            rows=[
                ["A", "100", "200", "=SUM(B2:C2)"],
                ["B", "50,5", "49.5", "=SUM(B3:C3)"],
                ["Media", "", "", "=AVERAGE(D2:D3)"],
            ],
            column_formats={"Concepto": "text", "Enero": "currency", "Febrero": "currency", "Total": "currency"},
        )
        grid = evaluate_sheet(sheet)
        self.assertEqual(grid[0][3], 300.0)
        self.assertEqual(grid[1][3], 100.0)
        self.assertEqual(grid[2][3], 200.0)
        self.assertEqual(cell_display(300.0, "currency"), "300,00 €")
        self.assertEqual(cell_display(0.35, "percent"), "35,0 %")
        self.assertEqual(cell_display(1234.6, "integer"), "1.235")

    def test_iferror_y_errores(self) -> None:
        sheet = SheetModel(
            name="E",
            headers=["A", "B"],
            rows=[
                ["10", "=A2/0"],
                ["5", "=IFERROR(A3/0, 7)"],
                ["1", "=IFERROR(A4*2, 0)"],
            ],
            column_formats={"A": "number", "B": "number"},
        )
        grid = evaluate_sheet(sheet)
        self.assertTrue(str(grid[0][1]).startswith("#"), grid[0][1])
        self.assertEqual(grid[1][1], 7.0)
        self.assertEqual(grid[2][1], 2.0)

    def test_grafico_de_hoja_excluye_totales(self) -> None:
        sheet = SheetModel(
            name="G",
            headers=["Mes", "Ventas"],
            rows=[["Ene", "10"], ["Feb", "20"], ["TOTAL", "30"]],
            column_formats={"Mes": "text", "Ventas": "currency"},
            total_rows=[2],
            chart=ChartSpec(chart_type="bar", title="Ventas", category_col=0, series_cols=[1]),
        )
        from core.charts import resolve_sheet_chart

        spec = resolve_sheet_chart(sheet)
        self.assertIsNotNone(spec)
        assert spec is not None
        self.assertEqual(spec.categories, ["Ene", "Feb"])
        self.assertEqual(spec.series[0]["values"], [10.0, 20.0])


class AiEngineTests(unittest.TestCase):
    def test_documento_en_blanco(self) -> None:
        report = ai_engine.create_blank_document(demo_brief(focus="report"))
        self.assertTrue(report.sections)
        self.assertTrue(report.title)
        pack = ai_engine.create_blank_document(demo_brief(focus="pack"))
        self.assertTrue(pack.sections)
        self.assertTrue(pack.sheets)

    def test_hojas_por_defecto_evaluan_sin_errores(self) -> None:
        sheets = ai_engine.build_default_sheets("Inventarios para pymes")
        self.assertGreaterEqual(len(sheets), 1)
        for sheet in sheets:
            grid = evaluate_sheet(sheet)
            for row in grid:
                for value in row:
                    self.assertFalse(isinstance(value, str) and value.startswith("#"), f"{sheet.name}: {row}")
            self.assertTrue(any(sheet.column_formats.get(h) != "text" for h in sheet.headers))
            formulas = [cell for row in sheet.rows for cell in row if isinstance(cell, str) and cell.startswith("=")]
            self.assertTrue(formulas, f"{sheet.name} sin fórmulas")

    def test_nombres_de_archivo(self) -> None:
        doc = DocumentModel(title="Informe de gestión: Área Comercial / 2026")
        name = ai_engine.export_filename(doc, ".pptx")
        self.assertTrue(name.endswith(".pptx"))
        self.assertNotIn(" ", name)
        self.assertNotIn(":", name)
        self.assertEqual(ai_engine.export_filename(doc, "pdf", "informe"), name.replace(".pptx", "") + "_informe.pdf")

    def test_hoja_en_blanco_con_nombre_unico(self) -> None:
        existing = ["Hoja 1", "Hoja 2"]
        sheet = ai_engine.blank_sheet("Hoja 1", existing)
        self.assertNotIn(sheet.name.lower(), {n.lower() for n in existing})
        self.assertTrue(sheet.name.startswith("Hoja"))
        self.assertTrue(sheet.headers)
        self.assertTrue(sheet.rows)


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


class PrivacyTests(unittest.TestCase):
    def test_claves_recuerdo_opcional(self) -> None:
        tmp = Path(tempfile.mkdtemp(prefix="docustudio_privacy_"))
        try:
            with mock.patch.dict(os.environ, {"APPDATA": str(tmp)}):
                self.assertEqual(privacy.load_remembered_keys(), {})
                self.assertTrue(privacy.save_remembered_keys({"gemini": "  clave-123  ", "inventada": "x"}))
                self.assertEqual(privacy.load_remembered_keys(), {"gemini": "clave-123"})
                self.assertTrue(privacy.has_remembered_keys())
                self.assertTrue(privacy.clear_remembered_keys())
                self.assertEqual(privacy.load_remembered_keys(), {})
                self.assertFalse(privacy.has_remembered_keys())
                self.assertFalse(privacy.settings_file().exists())
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_sesion_temporal_se_borra(self) -> None:
        tmp = Path(tempfile.mkdtemp(prefix="docustudio_ses_"))
        try:
            with mock.patch.object(privacy.tempfile, "gettempdir", return_value=str(tmp)), mock.patch.object(privacy, "_session_dir", None):
                session = privacy.start_session()
                self.assertTrue(session.exists())
                self.assertIn(str(tmp), str(session))
                (session / "prueba.bin").write_bytes(b"x" * 2048)
                self.assertGreaterEqual(privacy.session_size_bytes(), 2048)
                privacy.cleanup_session()
                self.assertFalse(session.exists())
                self.assertEqual(privacy.session_size_bytes(), 0)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_autodestruccion_solo_congelado(self) -> None:
        script = privacy.build_erase_script(r"C:\Apps\DocuStudioPro\DocuStudioPro.exe")
        self.assertIn("DocuStudioPro.exe", script)
        self.assertIn("del /f /q", script)
        self.assertFalse(privacy.is_frozen_exe())
        self.assertIsNone(privacy.schedule_self_delete())


if __name__ == "__main__":
    unittest.main(verbosity=2)
