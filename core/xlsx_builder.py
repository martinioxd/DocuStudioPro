"""Generador de libros .xlsx con fórmulas reales y gráficos nativos (openpyxl).

Cada hoja del modelo se escribe con:
- Fila 1: encabezados (para que las fórmulas =SUM(D2:D7) coincidan con la rejilla visible).
- Datos desde la fila 2; las celdas que empiezan por '=' se escriben como fórmulas
  nativas de Excel y se marcan para recálculo al abrir (`fullCalcOnLoad`).
- Formatos de número por columna: moneda €, porcentaje, entero, decimal.
- Filas de totales resaltadas (negrita + borde superior de acento).
- Gráfico nativo (barras, líneas, circular, anillos) con colores de la paleta.
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import DataPoint, Marker
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core.charts import resolve_sheet_chart
from core.formula_eval import cell_display, evaluate_sheet, parse_cell_for_excel
from core.models import DocumentModel, SheetModel, TableData
from core.palettes import Palette, get_palette, print_palette, resolve_document_palette
from core.pptx_builder import effective_sections

NUMBER_FORMATS: dict[str, str] = {
    "text": "@",
    "number": "#,##0.00",
    "currency": '#,##0.00 "€"',
    "percent": "0.0%",
    "integer": "#,##0",
}


def _argb(hex_color: str) -> str:
    from core.palettes import normalize_hex

    return "FF" + normalize_hex(hex_color).lstrip("#")


def _plain(hex_color: str) -> str:
    from core.palettes import normalize_hex

    return normalize_hex(hex_color).lstrip("#")


def _fill(hex_color: str) -> PatternFill:
    return PatternFill(fill_type="solid", start_color=_argb(hex_color), end_color=_argb(hex_color))


def _font(font_name: str, size: float, color: str, bold: bool = False, italic: bool = False) -> Font:
    return Font(name=font_name or "Calibri", size=size, color=_argb(color), bold=bold, italic=italic)


def _sheet_columns_display(sheet: SheetModel, computed: list[list[Any]]) -> list[list[str]]:
    """Texto visible estimado por celda para calcular anchos de columna."""
    out: list[list[str]] = []
    for r_idx, row in enumerate(sheet.rows):
        disp_row: list[str] = []
        for c_idx in range(len(sheet.headers)):
            header = sheet.headers[c_idx]
            fmt = sheet.column_formats.get(header, "text")
            raw = row[c_idx] if c_idx < len(row) else ""
            value = computed[r_idx][c_idx] if r_idx < len(computed) and c_idx < len(computed[r_idx]) else None
            if isinstance(raw, str) and raw.strip().startswith("="):
                disp_row.append(cell_display(value, fmt))
            elif fmt in ("currency", "percent", "integer", "number"):
                disp_row.append(cell_display(value, fmt))
            else:
                disp_row.append(str(raw))
        out.append(disp_row)
    return out


def _write_header(ws, sheet: SheetModel, pp: Palette, palette: Palette, header_fill: PatternFill) -> None:
    body_font = pp.body_font
    for c_idx, header in enumerate(sheet.headers, start=1):
        cell = ws.cell(row=1, column=c_idx, value=str(header))
        cell.fill = header_fill
        fmt = sheet.column_formats.get(header, "text")
        cell.font = _font(body_font, 11, pp.on_primary, bold=True)
        cell.alignment = Alignment(
            horizontal="left" if fmt == "text" else "right",
            vertical="center",
            indent=1,
            wrap_text=False,
        )
        cell.number_format = "@"
        cell.border = Border(bottom=Side(style="medium", color=_argb(pp.accent)))
    ws.row_dimensions[1].height = 27


def _write_sheet_data(wb, sheet: SheetModel, pp: Palette, palette: Palette, tab_index: int) -> Any:
    ws = wb.create_sheet(title=sheet.name)
    colors = list(palette.chart_colors) or ["#1D4ED8", "#0EA5E9", "#F59E0B", "#14B8A6"]
    try:
        ws.sheet_properties.tabColor = _argb(colors[tab_index % len(colors)])
    except Exception:
        pass

    headers = sheet.headers
    ncols = len(headers)
    total_set = set(sheet.total_rows)
    computed = evaluate_sheet(sheet)
    display = _sheet_columns_display(sheet, computed)

    header_fill = _fill(pp.primary)
    _write_header(ws, sheet, pp, palette, header_fill)

    body_font = pp.body_font or "Calibri"
    band_fill = _fill(pp.surface_alt)
    total_fill = _fill(pp.surface)
    thin_bottom = Border(bottom=Side(style="thin", color=_argb(pp.border)))
    total_border = Border(
        top=Side(style="medium", color=_argb(pp.accent)),
        bottom=Side(style="thin", color=_argb(pp.border)),
    )

    data_row_numbers: list[int] = []
    for r_idx, raw_row in enumerate(sheet.rows):
        excel_row = r_idx + 2
        is_total = r_idx in total_set
        if not is_total:
            data_row_numbers.append(excel_row)
        ws.row_dimensions[excel_row].height = 21
        for c_idx, header in enumerate(headers, start=1):
            raw_value = raw_row[c_idx - 1] if c_idx - 1 < len(raw_row) else ""
            fmt = sheet.column_formats.get(header, "text")
            value, is_formula = parse_cell_for_excel(raw_value, fmt)
            cell = ws.cell(row=excel_row, column=c_idx, value=value)
            if is_formula:
                cell.data_type = "f"
            cell.number_format = NUMBER_FORMATS.get(fmt, "@")
            cell.font = _font(body_font, 10.5, pp.text, bold=is_total)
            cell.alignment = Alignment(
                horizontal="left" if fmt == "text" else "right",
                vertical="center",
                indent=1,
                wrap_text=False,
            )
            if is_total:
                cell.fill = total_fill
                cell.border = total_border
            elif r_idx % 2 == 1:
                cell.fill = band_fill
                cell.border = thin_bottom
            else:
                cell.border = thin_bottom

    # Anchos de columna
    widths: list[float] = []
    for c_idx, header in enumerate(headers):
        candidates = [len(str(header)) + 3]
        for r_idx in range(len(sheet.rows)):
            text = display[r_idx][c_idx] if c_idx < len(display[r_idx]) else ""
            candidates.append(len(text) + 3)
        width = max(candidates)
        width = max(11.0, min(36.0, width * 1.05 if width > 14 else width))
        if c_idx == 0:
            width = max(15.0, min(30.0, width + 2))
        widths.append(width)
        ws.column_dimensions[get_column_letter(c_idx + 1)].width = width

    # Barras de datos discretas en columnas numéricas (sin porcentajes ni columnas de precio)
    if data_row_numbers:
        last_data_row = max(data_row_numbers)
        if last_data_row >= 2:
            for c_idx, header in enumerate(headers, start=1):
                fmt = sheet.column_formats.get(header, "text")
                low = header.lower()
                if fmt not in ("currency", "integer", "number"):
                    continue
                if "precio" in low or "price" in low or "crecimiento" in low:
                    continue
                try:
                    rule = DataBarRule(
                        start_type="num",
                        start_value=0,
                        end_type="max",
                        color=_plain(colors[0]),
                        showValue=True,
                        minLength=None,
                        maxLength=None,
                    )
                    col_letter = get_column_letter(c_idx)
                    ws.conditional_formatting.add(f"{col_letter}2:{col_letter}{last_data_row}", rule)
                except Exception:
                    continue
        if ncols > 0 and last_data_row >= 2:
            try:
                ws.auto_filter.ref = f"A1:{get_column_letter(ncols)}{last_data_row}"
            except Exception:
                pass

    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 100

    # Configuración de impresión
    try:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = "1:1"
        header_text = sheet.title or sheet.name
        ws.oddHeader.left.text = header_text[:90]
        ws.oddHeader.left.size = 11
        ws.oddHeader.left.font = f"{body_font},Bold"
        ws.oddHeader.left.color = _plain(pp.primary)
        ws.oddFooter.left.text = sheet.subtitle[:110] if sheet.subtitle else ""
        ws.oddFooter.left.size = 8
        ws.oddFooter.left.color = _plain(pp.muted)
        ws.oddFooter.right.text = "Página &P de &N"
        ws.oddFooter.right.size = 8
        ws.oddFooter.right.color = _plain(pp.muted)
    except Exception:
        pass

    # Gráfico nativo
    if sheet.chart is not None and data_row_numbers:
        try:
            _add_native_sheet_chart(ws, sheet, palette, colors, len(headers))
        except Exception:
            pass
    return ws


def _add_native_sheet_chart(ws, sheet: SheetModel, palette: Palette, colors: list[str], ncols: int) -> None:
    spec = resolve_sheet_chart(sheet)
    if spec is None:
        return
    chart_model = sheet.chart.normalized()
    cat_col = chart_model.category_col if chart_model.category_col is not None else 0
    series_cols = [c for c in chart_model.series_cols if 0 <= c < ncols and c != cat_col]
    if not series_cols:
        return
    data_rows = [r + 2 for r in range(len(sheet.rows)) if r not in set(sheet.total_rows)]
    if not data_rows:
        return
    last_row = max(data_rows)
    if last_row < 2:
        return
    values_ref = Reference(ws, min_col=1, max_col=ncols, min_row=1, max_row=last_row)
    cats_ref = Reference(ws, min_col=cat_col + 1, min_row=2, max_row=last_row)

    ctype = chart_model.chart_type
    if ctype == "line":
        chart = LineChart()
        chart.grouping = "standard"
    elif ctype == "pie":
        chart = PieChart()
    elif ctype == "doughnut":
        chart = DoughnutChart()
        try:
            chart.holeSize = 58
        except Exception:
            pass
    else:
        chart = BarChart()
        chart.type = "col"
        chart.grouping = "stacked" if chart_model.stacked else "clustered"
        chart.overlap = 100 if chart_model.stacked else -8
        chart.gapWidth = 65

    chart.title = spec.title or None
    chart.height = 9.4
    chart.width = 19.5
    try:
        chart.style = 2
    except Exception:
        pass

    if ctype in ("pie", "doughnut"):
        # Solo la primera serie con columnas seleccionadas como categorías y valores
        ser_col = series_cols[0]
        data_ref = Reference(ws, min_col=ser_col + 1, min_row=1, max_row=last_row)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        if chart.series:
            ser = chart.series[0]
            try:
                for idx in range(len(spec.categories)):
                    dp = DataPoint(idx=idx)
                    dp.graphicalProperties = GraphicalProperties(solidFill=_plain(colors[idx % len(colors)]))
                    ser.data_points.append(dp)
                ser.graphicalProperties = GraphicalProperties(ln=None)
            except Exception:
                pass
        try:
            chart.dataLabels = DataLabelList()
            chart.dataLabels.showPercent = True
            chart.dataLabels.showVal = False
            chart.dataLabels.showCatName = False
            chart.dataLabels.showSerName = False
            chart.dataLabels.showLeaderLines = True
        except Exception:
            pass
        chart.legend = None
    else:
        # Añadir solo las columnas de serie (no todas las columnas de la tabla)
        for i, col_idx in enumerate(series_cols):
            ref = Reference(ws, min_col=col_idx + 1, min_row=1, max_row=last_row)
            chart.add_data(ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        for i, series in enumerate(chart.series):
            color = _plain(colors[i % len(colors)])
            if ctype == "line":
                series.graphicalProperties = GraphicalProperties()
                series.graphicalProperties.line.solidFill = color
                series.graphicalProperties.line.width = 28000  # ~2.2 pt en EMU
                series.marker = Marker(symbol="circle", size=6)
                series.marker.graphicalProperties = GraphicalProperties(solidFill=color)
                series.marker.graphicalProperties.line.solidFill = color
                series.smooth = False
            else:
                gp = GraphicalProperties(solidFill=color)
                gp.line.solidFill = color
                series.graphicalProperties = gp
        try:
            if len(series_cols) > 1 or chart_model.stacked:
                chart.legend.position = "b"
                chart.legend.overlay = False
            else:
                chart.dataLabels = DataLabelList()
                chart.dataLabels.showVal = True
                chart.dataLabels.showSerName = False
                chart.dataLabels.showCatName = False
                chart.dataLabels.showLegendKey = False
                chart.legend = None
        except Exception:
            pass
        try:
            chart.x_axis.delete = False
            chart.y_axis.delete = False
            chart.y_axis.numFmt = "#,##0"
            chart.y_axis.majorGridlines.spPr = GraphicalProperties(ln=None)
        except Exception:
            pass

    anchor_col = get_column_letter(ncols + 2)
    ws.add_chart(chart, f"{anchor_col}2")


def _summary_sheet(wb, doc: DocumentModel, pp: Palette, palette: Palette) -> Any:
    ws = wb.active
    ws.title = "Resumen"
    headers = ["Sección", "Tipo", "Título", "Idea clave", "Contenido"]
    rows: list[list[str]] = []
    for idx, section in enumerate(effective_sections(doc), start=1):
        content_parts = list(section.bullets)
        if section.body.strip():
            content_parts.append(section.body.strip().replace("\n", " "))
        if section.metrics:
            content_parts.append(" · ".join(f"{m.get('value', '')} {m.get('label', '')}".strip() for m in section.metrics))
        rows.append(
            [
                str(idx),
                section.kind or "content",
                section.title,
                section.callout,
                " | ".join(content_parts)[:900],
            ]
        )
    if not rows:
        rows.append(["1", "content", doc.title, doc.subtitle, "Sin contenido todavía."])

    headers_fill = _fill(pp.primary)
    for c_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c_idx, value=header)
        cell.fill = headers_fill
        cell.font = _font(pp.body_font, 11, pp.on_primary, bold=True)
        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        cell.border = Border(bottom=Side(style="medium", color=_argb(pp.accent)))
    ws.row_dimensions[1].height = 27
    band_fill = _fill(pp.surface_alt)
    for r_idx, row in enumerate(rows, start=2):
        for c_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            cell.font = _font(pp.body_font, 10.5, pp.text)
            cell.alignment = Alignment(horizontal="center" if c_idx == 1 else "left", vertical="top", wrap_text=c_idx >= 3, indent=1)
            cell.border = Border(bottom=Side(style="thin", color=_argb(pp.border)))
            if r_idx % 2 == 1:
                cell.fill = band_fill
        ws.row_dimensions[r_idx].height = 30
    for c_idx, width in enumerate([10, 13, 36, 34, 60], start=1):
        ws.column_dimensions[get_column_letter(c_idx)].width = width
    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False
    try:
        ws.sheet_properties.tabColor = _argb(pp.primary)
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    except Exception:
        pass
    return ws


def build_xlsx(doc_model: DocumentModel, out_path: str) -> str:
    """Genera el libro .xlsx con fórmulas reales y gráficos nativos."""
    doc = doc_model.normalized()
    palette, from_template = resolve_document_palette(doc)
    if not from_template:
        palette = get_palette(doc.palette)
    pp = print_palette(palette)

    wb = Workbook()
    # La hoja por defecto se reutiliza o elimina
    if doc.sheets:
        wb.remove(wb.active)
        for idx, sheet in enumerate(doc.sheets):
            _write_sheet_data(wb, sheet, pp, palette, idx)
    else:
        _summary_sheet(wb, doc, pp, palette)

    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:
        pass
    try:
        wb.properties.title = doc.title
        wb.properties.creator = doc.author or doc.company or "DocuStudio Pro"
        wb.properties.subject = doc.subtitle
        wb.properties.description = "Generado con DocuStudio Pro"
    except Exception:
        pass

    if not wb.worksheets:
        # Un libro siempre necesita al menos una hoja visible
        ws = wb.create_sheet(title="Resumen")
        ws["A1"] = doc.title

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    wb.close()
    return str(out)
