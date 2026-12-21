"""Tests del motor de generación y plantillas base de DocuStudio Pro.

Ejecutar con:
    uv run python -m unittest tests/test_ai_engine.py -v
"""

from __future__ import annotations

import unittest

from core import ai_engine
from core.formula_eval import evaluate_sheet
from core.models import Brief, DocumentModel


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


if __name__ == "__main__":
    unittest.main(verbosity=2)
