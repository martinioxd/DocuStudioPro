"""Tests del evaluador de fórmulas y resolución de gráficos de hojas.

Ejecutar con:
    uv run python -m unittest tests/test_formula_eval.py -v
"""

from __future__ import annotations

import unittest

from core.charts import resolve_sheet_chart
from core.formula_eval import cell_display, col_to_index, evaluate_sheet, index_to_col
from core.models import ChartSpec, SheetModel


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
        spec = resolve_sheet_chart(sheet)
        self.assertIsNotNone(spec)
        assert spec is not None
        self.assertEqual(spec.categories, ["Ene", "Feb"])
        self.assertEqual(spec.series[0]["values"], [10.0, 20.0])


if __name__ == "__main__":
    unittest.main(verbosity=2)
