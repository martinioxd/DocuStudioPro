"""Generador de informes .docx editables con python-docx.

- Portada con banda de color de la paleta, título, subtítulo y metadatos.
- Página de contenido (índice) y secciones con títulos jerárquicos.
- Tablas con estilo propio (cabecera de color, filas alternas, bordes finos).
- Llamadas destacadas, métricas en tarjetas, imágenes y gráficos PNG.
- Hojas Excel incrustadas como tabla calculada + gráfico (si el documento las tiene).
- Soporte de plantilla .docx: conserva estilos y configuración de página,
  sustituye el cuerpo y reutiliza la paleta del tema.
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from core.charts import render_chart_png, resolve_sheet_chart
from core.formula_eval import cell_display, evaluate_sheet
from core.models import DocumentModel, Section, SheetModel, TableData
from core.palettes import EditorialStyle, Palette, get_palette, get_style, print_palette, resolve_document_palette
from core.pptx_builder import effective_sections

PAGE_W_CM = 17.0  # ancho útil A4 con márgenes de 2 cm
CONTENT_W = PAGE_W_CM


# ---------------------------------------------------------------------------
# Helpers XML / estilos
# ---------------------------------------------------------------------------


def _rgb(hex_color: str) -> RGBColor:
    from core.palettes import normalize_hex

    return RGBColor.from_string(normalize_hex(hex_color).lstrip("#"))


def _hex(color: str) -> str:
    from core.palettes import normalize_hex

    return normalize_hex(color).lstrip("#")


def _style_run(run, size: float, color: str, font: str, bold: bool = False, italic: bool = False) -> None:
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = font or "Calibri"
    run.font.color.rgb = _rgb(color)
    try:
        r_pr = run._element.get_or_add_rPr()
        r_fonts = r_pr.get_or_add_rFonts()
        r_fonts.set(qn("w:eastAsia"), font or "Calibri")
        r_fonts.set(qn("w:cs"), font or "Calibri")
    except Exception:
        pass


def _add_runs_with_bold(paragraph, text: str, size: float, color: str, font: str, bold: bool = False, italic: bool = False) -> None:
    if "**" in (text or ""):
        pieces = text.split("**")
        for i, piece in enumerate(pieces):
            if piece:
                run = paragraph.add_run(piece)
                _style_run(run, size, color, font, bold or (i % 2 == 1), italic)
    else:
        run = paragraph.add_run(text or "")
        _style_run(run, size, color, font, bold, italic)


def _para(
    doc,
    text: str = "",
    size: float = 10.5,
    color: str = "#1F2937",
    font: str = "Calibri",
    bold: bool = False,
    italic: bool = False,
    align=None,
    space_before: float = 0,
    space_after: float = 4,
    line_spacing: float = 1.14,
    keep_with_next: bool = False,
    page_break_before: bool = False,
    left_indent: float = 0.0,
):
    p = doc.add_paragraph() if hasattr(doc, "add_paragraph") else doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing
    pf.keep_with_next = keep_with_next
    pf.page_break_before = page_break_before
    if left_indent:
        pf.left_indent = Cm(left_indent)
    if align is not None:
        p.alignment = align
    if text:
        _add_runs_with_bold(p, text, size, color, font, bold, italic)
    return p


def _para_bottom_border(paragraph, color: str, sz: int = 8, space: int = 4) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    for old in p_pr.findall(qn("w:pBdr")):
        p_pr.remove(old)
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), _hex(color))
    p_bdr.append(bottom)
    p_pr.insert_element_before(
        p_bdr,
        "w:shd",
        "w:tabs",
        "w:suppressAutoHyphens",
        "w:spacing",
        "w:ind",
        "w:contextualSpacing",
        "w:jc",
        "w:rPr",
    )


def _spacer(doc, pts: float = 6) -> None:
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = Pt(max(1.0, pts))
    run = p.add_run(" ")
    run.font.size = Pt(max(1.0, min(pts, 6)))


def _shade_cell(cell, color: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for old in tc_pr.findall(qn("w:shd")):
        tc_pr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), _hex(color))
    tc_pr.insert_element_before(
        shd,
        "w:noWrap",
        "w:tcMar",
        "w:textDirection",
        "w:tcFitText",
        "w:vAlign",
        "w:hideMark",
    )


def _cell_margins(cell, top: float = 0.1, left: float = 0.15, bottom: float = 0.1, right: float = 0.15) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for old in tc_pr.findall(qn("w:tcMar")):
        tc_pr.remove(old)
    mar = OxmlElement("w:tcMar")
    for edge, value in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:w"), str(int(Cm(value).twips)))
        node.set(qn("w:type"), "dxa")
        mar.append(node)
    tc_pr.insert_element_before(
        mar,
        "w:textDirection",
        "w:tcFitText",
        "w:vAlign",
        "w:hideMark",
    )


def _cell_borders(cell, **edges) -> None:
    """edges: top=("single", "#hex", 8), left=..., bottom=..., right=... (sz en octavos de punto)."""
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = tc_pr.find(qn("w:tcBorders"))
    if tc_borders is None:
        tc_borders = OxmlElement("w:tcBorders")
        tc_pr.insert_element_before(
            tc_borders,
            "w:shd",
            "w:noWrap",
            "w:tcMar",
            "w:textDirection",
            "w:tcFitText",
            "w:vAlign",
            "w:hideMark",
        )
    for edge in ("top", "left", "bottom", "right"):
        old = tc_borders.find(qn(f"w:{edge}"))
        if old is not None:
            tc_borders.remove(old)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        if edge in edges and edges[edge] is not None:
            val, color, sz = edges[edge]
            node = OxmlElement(f"w:{edge}")
            node.set(qn("w:val"), val)
            node.set(qn("w:sz"), str(int(sz)))
            node.set(qn("w:space"), "0")
            node.set(qn("w:color"), _hex(color))
            tc_borders.append(node)
    # Orden interno de tcBorders: top, left, bottom, right, insideH, insideV, tl2br, tr2bl
    order = ["top", "left", "bottom", "right", "insideH", "insideV", "tl2br", "tr2bl"]
    children = list(tc_borders)
    children.sort(key=lambda el: order.index(el.tag.split("}")[-1]) if el.tag.split("}")[-1] in order else 99)
    for child in children:
        tc_borders.append(child)


def _table_no_borders(table) -> None:
    tbl_pr = table._tbl.tblPr
    for old in tbl_pr.findall(qn("w:tblBorders")):
        tbl_pr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:val"), "nil")
        borders.append(node)
    tbl_pr.insert_element_before(
        borders,
        "w:shd",
        "w:tblLayout",
        "w:tblCellMar",
        "w:tblLook",
        "w:tblCaption",
        "w:tblDescription",
    )


def _table_grid_borders(table, color: str, sz: int = 4) -> None:
    tbl_pr = table._tbl.tblPr
    for old in tbl_pr.findall(qn("w:tblBorders")):
        tbl_pr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:val"), "single")
        node.set(qn("w:sz"), str(sz))
        node.set(qn("w:space"), "0")
        node.set(qn("w:color"), _hex(color))
        borders.append(node)
    tbl_pr.insert_element_before(
        borders,
        "w:shd",
        "w:tblLayout",
        "w:tblCellMar",
        "w:tblLook",
        "w:tblCaption",
        "w:tblDescription",
    )


def _set_col_widths(table, widths_cm: list[float]) -> None:
    table.autofit = False
    try:
        tbl_pr = table._tbl.tblPr
        layout = OxmlElement("w:tblLayout")
        layout.set(qn("w:type"), "fixed")
        for old in tbl_pr.findall(qn("w:tblLayout")):
            tbl_pr.remove(old)
        tbl_pr.insert_element_before(
            layout,
            "w:tblCellMar",
            "w:tblLook",
            "w:tblCaption",
            "w:tblDescription",
        )
    except Exception:
        pass
    for i, width in enumerate(widths_cm):
        if i < len(table.columns):
            table.columns[i].width = Cm(width)
        for cell in table.columns[i].cells:
            cell.width = Cm(width)


def _set_row_height(row, height_cm: float, exact: bool = False) -> None:
    row.height = Cm(height_cm)
    row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY if exact else WD_ROW_HEIGHT_RULE.AT_LEAST


def _cell_text(cell, lines: list[tuple[str, float, str, bool, bool]], align=None, space_after: float = 0) -> None:
    """Escribe líneas en una celda: (texto, tamaño, color, negrita, cursiva)."""
    # La primera celda ya trae un párrafo vacío
    for i, (text, size, color, bold, italic) in enumerate(lines):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(space_after if i < len(lines) - 1 else 0)
        pf.line_spacing = 1.08
        if align is not None:
            p.alignment = align
        _add_runs_with_bold(p, text, size, color, BENCH_FONT, bold, italic)


BENCH_FONT = "Calibri"


def _clear_paragraph(paragraph) -> None:
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)


def _add_page_field(paragraph, size: float, color: str, font: str) -> None:
    run = paragraph.add_run()
    _style_run(run, size, color, font)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instr)
    run._r.append(separate)
    run._r.append(text)
    run._r.append(end)


# ---------------------------------------------------------------------------
# Documento base y plantilla
# ---------------------------------------------------------------------------


def _open_document(doc_model: DocumentModel) -> tuple[Any, bool]:
    template = (doc_model.template_path or "").strip()
    if template and template.lower().endswith(".docx") and os.path.exists(template):
        try:
            document = Document(template)
            body = document.element.body
            sect_pr = body.sectPr
            for child in list(body):
                if child is not sect_pr:
                    body.remove(child)
            return document, True
        except Exception as exc:
            raise RuntimeError(
                f"No se pudo abrir la plantilla Word «{Path(template).name}». "
                "Comprueba que sea un .docx válido o elige otra."
            ) from exc
    return Document(), False


def _configure_page(document) -> None:
    for section in document.sections:
        try:
            section.page_width = Cm(21.0)
            section.page_height = Cm(29.7)
            section.left_margin = Cm(2.0)
            section.right_margin = Cm(2.0)
            section.top_margin = Cm(1.9)
            section.bottom_margin = Cm(1.8)
            section.header_distance = Cm(0.9)
            section.footer_distance = Cm(0.85)
        except Exception:
            continue


def _set_header_footer(document, doc: DocumentModel, pp: Palette) -> None:
    for section in document.sections:
        # Cabecera
        header = section.header
        header.is_linked_to_previous = False
        h_par = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        _clear_paragraph(h_par)
        h_par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        h_par.paragraph_format.space_after = Pt(2)
        run = h_par.add_run((doc.title or "")[:90])
        _style_run(run, 8.5, pp.muted, pp.body_font)
        _para_bottom_border(h_par, pp.border, sz=4, space=2)
        # Footer
        footer = section.footer
        footer.is_linked_to_previous = False
        f_par = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        _clear_paragraph(f_par)
        f_par.paragraph_format.space_before = Pt(2)
        f_par.paragraph_format.tab_stops.clear_all()
        f_par.paragraph_format.tab_stops.add_tab_stop(Cm(PAGE_W_CM), alignment=2)  # derecha
        left = "  ·  ".join(x for x in (doc.title, doc.company) if x)
        run = f_par.add_run(left[:95])
        _style_run(run, 8.5, pp.muted, pp.body_font)
        run = f_par.add_run("\tPágina ")
        _style_run(run, 8.5, pp.muted, pp.body_font)
        _add_page_field(f_par, 8.5, pp.muted, pp.body_font)


# ---------------------------------------------------------------------------
# Portada e índice
# ---------------------------------------------------------------------------


def _add_cover(document, doc: DocumentModel, palette: Palette) -> None:
    _spacer(document, 10)
    table = document.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _table_no_borders(table)
    _set_col_widths(table, [CONTENT_W])
    row = table.rows[0]
    _set_row_height(row, 13.4)
    cell = table.cell(0, 0)
    _shade_cell(cell, palette.bg)
    _cell_margins(cell, top=1.0, left=1.1, bottom=1.0, right=1.1)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    focus_tag = {
        "presentation": "PRESENTACIÓN",
        "report": "INFORME EJECUTIVO",
        "spreadsheet": "MODELO FINANCIERO",
        "pack": "DOCUMENTO EJECUTIVO",
    }.get(doc.focus, "DOCUMENTO")

    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(12)
    run = p.add_run(focus_tag)
    _style_run(run, 9.5, palette.accent, palette.body_font, bold=True)

    title = (doc.title or "Documento sin título").strip()
    p = cell.add_paragraph()
    p.paragraph_format.space_after = Pt(12)
    p.paragraph_format.line_spacing = 0.98
    run = p.add_run(title[:140])
    _style_run(run, 30 if len(title) <= 55 else (24 if len(title) <= 95 else 20), palette.text, palette.title_font, bold=True)

    rule = cell.add_paragraph()
    rule.paragraph_format.space_after = Pt(14)
    rule.paragraph_format.line_spacing = Pt(2)
    run = rule.add_run(" ")
    run.font.size = Pt(2)
    _para_bottom_border(rule, palette.accent, sz=22, space=1)

    if doc.subtitle:
        p = cell.add_paragraph()
        p.paragraph_format.space_after = Pt(18)
        p.paragraph_format.line_spacing = 1.12
        run = p.add_run(doc.subtitle[:320])
        _style_run(run, 14.5, palette.muted, palette.body_font)

    meta_lines: list[str] = []
    if doc.author and doc.company:
        meta_lines.append(f"{doc.author}  ·  {doc.company}")
    elif doc.author:
        meta_lines.append(doc.author)
    elif doc.company:
        meta_lines.append(doc.company)
    second = "  ·  ".join(x for x in (f"Cliente: {doc.client}" if doc.client else "", doc.date) if x)
    if second:
        meta_lines.append(second)
    for line in meta_lines:
        p = cell.add_paragraph()
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.1
        run = p.add_run(line[:160])
        _style_run(run, 10.5, palette.muted, palette.body_font)

    # Segunda banda fina de color
    _spacer(document, 4)
    band = document.add_table(rows=1, cols=3)
    band.alignment = WD_TABLE_ALIGNMENT.CENTER
    _table_no_borders(band)
    _set_col_widths(band, [CONTENT_W * 0.5, CONTENT_W * 0.3, CONTENT_W * 0.2])
    for i, color in enumerate((palette.primary, palette.accent, palette.surface_alt)):
        c = band.cell(0, i)
        _shade_cell(c, color)
        _cell_margins(c, top=0.06, left=0, bottom=0.06, right=0)
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = Pt(2)
        p.add_run(" ").font.size = Pt(2)
    _set_row_height(band.rows[0], 0.3, exact=True)


def _add_toc(document, doc: DocumentModel, pp: Palette, entries: list[tuple[str, str]]) -> None:
    h = _para(
        document,
        "Contenido",
        18,
        pp.primary,
        pp.title_font,
        bold=True,
        space_before=4,
        space_after=10,
        page_break_before=True,
        keep_with_next=True,
    )
    _para_bottom_border(h, pp.accent, sz=12, space=4)
    for idx, (label, title) in enumerate(entries, start=1):
        p = document.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(2)
        pf.space_after = Pt(7)
        pf.left_indent = Cm(0.1)
        pf.line_spacing = 1.1
        run = p.add_run(f"{idx:02d}   ")
        _style_run(run, 10.5, pp.accent, pp.body_font, bold=True)
        run = p.add_run(title[:120] or "Sin título")
        _style_run(run, 11, pp.text, pp.body_font, bold=False)
        if label:
            run = p.add_run(f"   ·   {label}")
            _style_run(run, 8.5, pp.muted, pp.body_font, italic=True)


# ---------------------------------------------------------------------------
# Secciones
# ---------------------------------------------------------------------------


def _add_section_heading(
    document,
    title: str,
    pp: Palette,
    page_break: bool = False,
    number: int | None = None,
    style: EditorialStyle | None = None,
) -> None:
    p = document.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(6 if page_break else 14)
    pf.space_after = Pt(8)
    pf.keep_with_next = True
    pf.page_break_before = page_break
    pf.line_spacing = 1.04
    base_title = title or "Sección"
    if number is not None and style and style.numbered_sections:
        run = p.add_run(f"{number}. {base_title}")
        _style_run(run, 17.5, pp.primary, pp.title_font, bold=True)
    else:
        if number is not None:
            prefix = f"{number:02d}   "
            size = 20 if (style and style.swiss_big_numbers) else 17
            run = p.add_run(prefix)
            _style_run(run, size, pp.accent, pp.title_font, bold=True)
        run = p.add_run(base_title)
        _style_run(run, 17.5, pp.primary, pp.title_font, bold=True)
    _para_bottom_border(p, pp.border, sz=8, space=5)


def _add_code_block(document, code: str, code_lang: str, pp: Palette, style: EditorialStyle) -> None:
    if not (code or "").strip():
        return
    _spacer(document, 3)
    table = document.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_col_widths(table, [CONTENT_W])
    cell = table.cell(0, 0)
    bg = "#F1F5F9" if style.key in ("informe_tecnico", "ejecutivo_corporativo", "minimalista_blanco") else pp.surface
    _shade_cell(cell, bg)
    _cell_margins(cell, top=0.16, left=0.25, bottom=0.16, right=0.25)
    _cell_borders(
        cell,
        top=("single", pp.border, 6),
        left=("single", pp.primary, 18),
        bottom=("single", pp.border, 6),
        right=("single", pp.border, 6),
    )
    runs: list[tuple[str, float, str, bool, bool]] = []
    if code_lang:
        runs.append((f"[{code_lang.upper()}]\n", 8.0, pp.accent, True, False))
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.12
    mono_font = getattr(pp, "mono_font", "Consolas") or "Consolas"
    if code_lang:
        r_lang = p.add_run(f"{code_lang.upper()}\n")
        _style_run(r_lang, 8.0, pp.accent, pp.body_font, bold=True)
    r_code = p.add_run(code.rstrip())
    _style_run(r_code, 9.0, pp.text, mono_font, bold=False)
    _spacer(document, 4)


def _add_metrics(document, metrics: list[dict[str, str]], pp: Palette) -> None:
    items = metrics[:4]
    if not items:
        return
    _spacer(document, 4)
    n = len(items)
    table = document.add_table(rows=1, cols=n)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _table_no_borders(table)
    gap = 0.25
    col_w = (CONTENT_W - gap * (n - 1)) / n
    _set_col_widths(table, [col_w] * n)
    row = table.rows[0]
    _set_row_height(row, 2.35)
    for i, metric in enumerate(items):
        cell = table.cell(0, i)
        _shade_cell(cell, pp.surface)
        _cell_margins(cell, top=0.25, left=0.3, bottom=0.25, right=0.3)
        _cell_borders(cell, top=("single", pp.accent if i % 2 else pp.primary, 24))
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        value = str(metric.get("value", ""))
        _cell_text(
            cell,
            [
                (value, 23 if len(value) <= 8 else 17, pp.primary if i % 2 == 0 else pp.accent, True, False),
                (str(metric.get("label", "")), 9, pp.muted, False, False),
            ],
            space_after=3,
        )
        # Separación entre tarjetas con un párrafo de relleno no es posible dentro de la tabla:
        # se simula con el margen izquierdo/derecho de la celda.
        if i > 0:
            _cell_borders(cell, left=("single", "#FFFFFF", 20), top=("single", pp.accent if i % 2 else pp.primary, 24))
    _spacer(document, 6)


def _add_bullets(document, bullets: list[str], pp: Palette) -> None:
    for bullet in bullets[:3]:
        p = document.add_paragraph()
        pf = p.paragraph_format
        pf.left_indent = Cm(0.65)
        pf.first_line_indent = Cm(-0.4)
        pf.space_before = Pt(1)
        pf.space_after = Pt(4)
        pf.line_spacing = 1.12
        run = p.add_run("•   ")
        _style_run(run, 11, pp.accent, pp.body_font, bold=True)
        _add_runs_with_bold(p, bullet, 10.8, pp.text, pp.body_font)


def _add_body(document, text: str, pp: Palette, size: float = 10.6) -> None:
    paragraphs = [p.strip() for p in (text or "").replace("\r\n", "\n").split("\n") if p.strip()]
    for para in paragraphs:
        _para(
            document,
            para,
            size,
            pp.text,
            pp.body_font,
            space_after=6,
            line_spacing=1.2,
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        )


def _add_callout(document, text: str, pp: Palette) -> None:
    if not (text or "").strip():
        return
    _spacer(document, 4)
    table = document.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _table_no_borders(table)
    _set_col_widths(table, [CONTENT_W])
    cell = table.cell(0, 0)
    _shade_cell(cell, pp.surface)
    _cell_margins(cell, top=0.22, left=0.35, bottom=0.22, right=0.3)
    _cell_borders(cell, left=("single", pp.accent, 28))
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.12
    _add_runs_with_bold(p, text, 10.5, pp.primary if not pp.is_dark else pp.text, pp.body_font, bold=True)
    _spacer(document, 6)


def _display_col_widths(headers: list[str], rows: list[list[str]], total_w: float) -> list[float]:
    ncols = len(headers)
    if ncols == 0:
        return []
    weights: list[float] = []
    for c in range(ncols):
        lengths = [len(str(headers[c]))] + [len(str(r[c])) if c < len(r) else 0 for r in rows[:25]]
        longest = max(lengths) if lengths else 4
        weights.append(max(4.0, min(36.0, float(longest))) + 2.0)
    total = sum(weights) or 1.0
    widths = [total_w * wt / total for wt in weights]
    min_w = min(2.0, total_w / max(1, ncols))
    # Asegurar ancho mínimo reequilibrando las columnas holgadas
    for _ in range(6):
        deficit = sum(max(0.0, min_w - w) for w in widths)
        if deficit <= 0.01:
            break
        flexible = [i for i, w in enumerate(widths) if w > min_w + 0.005]
        pool = sum(widths[i] - min_w for i in flexible)
        if pool <= 0.01:
            break
        for i in flexible:
            widths[i] -= deficit * (widths[i] - min_w) / pool
        widths = [max(min_w, w) for w in widths]
    total_now = sum(widths) or 1.0
    widths = [w * total_w / total_now for w in widths]
    return widths[:ncols]


def _add_data_table(
    document,
    table_data: TableData,
    pp: Palette,
    max_rows: int = 26,
    highlight_last: bool = False,
) -> None:
    headers = list(table_data.headers)
    rows = [list(r) for r in table_data.rows]
    if not headers:
        return
    ncols = len(headers)
    truncated = len(rows) > max_rows
    shown = rows[:max_rows]
    for r in shown:
        while len(r) < ncols:
            r.append("")
    widths = _display_col_widths(headers, shown, CONTENT_W)
    table = document.add_table(rows=len(shown) + 1, cols=ncols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = document.styles["Table Grid"] if "Table Grid" in [s.name for s in document.styles] else None
    _set_col_widths(table, widths)
    font_size = 9.6 if len(shown) <= 7 else (8.8 if len(shown) <= 14 else 8.2)

    header_row = table.rows[0]
    _set_row_height(header_row, 0.72)
    try:
        tr_pr = header_row._tr.get_or_add_trPr()
        tbl_header = OxmlElement("w:tblHeader")
        tbl_header.set(qn("w:val"), "true")
        tr_pr.append(tbl_header)
    except Exception:
        pass
    for c in range(ncols):
        cell = table.cell(0, c)
        _shade_cell(cell, pp.primary)
        _cell_margins(cell, top=0.1, left=0.14, bottom=0.1, right=0.14)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _cell_text(cell, [(str(headers[c]), font_size, pp.on_primary, True, False)])
        _cell_borders(
            cell,
            top=("single", pp.primary, 4),
            left=("single", pp.primary, 4),
            bottom=("single", pp.primary, 4),
            right=("single", pp.primary, 4),
        )

    for r_idx, row in enumerate(shown, start=1):
        is_last_total = highlight_last and r_idx == len(shown)
        fill = pp.surface if r_idx % 2 == 1 else pp.surface_alt
        if pp.surface.lower() == pp.bg.lower():
            fill = pp.surface if r_idx % 2 == 1 else pp.surface_alt
        tr = table.rows[r_idx]
        _set_row_height(tr, 0.5)
        for c in range(ncols):
            cell = table.cell(r_idx, c)
            _shade_cell(cell, fill)
            _cell_margins(cell, top=0.07, left=0.14, bottom=0.07, right=0.14)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            value = str(row[c]) if c < len(row) else ""
            _cell_text(cell, [(value, font_size, pp.text, is_last_total, False)])
            _cell_borders(
                cell,
                top=("single", pp.border, 4),
                left=("single", pp.border, 4),
                bottom=("single", pp.border, 4),
                right=("single", pp.border, 4),
            )
    _spacer(document, 3)
    caption = table_data.caption
    if truncated:
        extra = f"Se muestran las primeras {max_rows} filas de {len(rows)}."
        caption = f"{caption} {extra}".strip()
    if caption:
        _para(document, caption, 8.6, pp.muted, pp.body_font, italic=True, space_after=6)


def _add_chart_image(document, chart, palette: Palette, pp: Palette, session_dir: Path, name: str) -> None:
    if chart is None or not chart.categories or not chart.series:
        return
    out = session_dir / "charts" / f"{name}.png"
    rendered = render_chart_png(chart, palette, out, width=9.2, height=4.9, dpi=170)
    if not rendered or not os.path.exists(rendered):
        return
    _spacer(document, 4)
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    run = p.add_run()
    run.add_picture(rendered, width=Cm(15.8))
    if chart.title:
        _para(document, chart.title, 8.6, pp.muted, pp.body_font, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)


def _add_section_image(document, path: str, caption: str, pp: Palette) -> None:
    if not path or not os.path.exists(path):
        return
    try:
        from PIL import Image

        with Image.open(path) as img:
            iw, ih = img.size
        if iw < 1 or ih < 1:
            return
        max_w_cm = 15.5
        max_h_cm = 10.5
        ratio = iw / ih
        width_cm = max_w_cm
        height_cm = width_cm / ratio
        if height_cm > max_h_cm:
            height_cm = max_h_cm
            width_cm = height_cm * ratio
        _spacer(document, 4)
        p = document.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        run = p.add_run()
        run.add_picture(path, width=Cm(width_cm), height=Cm(height_cm))
        if caption:
            _para(document, caption, 8.6, pp.muted, pp.body_font, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)
    except Exception:
        return


def _render_section(
    document,
    section: Section,
    doc: DocumentModel,
    palette: Palette,
    pp: Palette,
    session_dir: Path,
    number: int,
    page_break: bool,
    index: int,
    style: EditorialStyle | None = None,
) -> None:
    active_style = style or get_style(doc.palette)
    kind = section.kind
    if kind == "cover":
        return
    title = section.title or ("Cierre" if kind == "closing" else "Sección")
    _add_section_heading(document, title, pp, page_break=page_break, number=number, style=active_style)
    if section.subtitle:
        _para(document, section.subtitle, 10.8, pp.muted, pp.body_font, italic=True, space_after=8, keep_with_next=True)

    if kind == "quote":
        quote = section.title or section.body
        p = _para(document, f"“{quote}”", 16, pp.primary, pp.title_font, bold=True, italic=True, space_after=6, line_spacing=1.15)
        _para_bottom_border(p, pp.accent, sz=12, space=8)
        if section.subtitle:
            _para(document, f"— {section.subtitle}", 10, pp.muted, pp.body_font, space_after=8)
        _add_callout(document, section.callout, pp)
        return

    has_special = bool(
        section.metrics
        or (section.table and section.table.headers)
        or (section.chart and section.chart.series)
        or section.code.strip()
    )
    if section.image and os.path.exists(section.image):
        _add_section_image(document, section.image, section.image_caption, pp)
    if section.metrics:
        _add_metrics(document, section.metrics, pp)
    if section.bullets:
        _add_bullets(document, section.bullets, pp)
    if section.body.strip():
        _add_body(document, section.body, pp)
    if section.code.strip():
        _add_code_block(document, section.code, section.code_lang, pp, active_style)
    if section.table and section.table.headers:
        _add_data_table(document, section.table, pp)
    if section.chart and section.chart.series:
        _add_chart_image(document, section.chart, palette, pp, session_dir, f"sec_{index}")
    if not has_special and not section.image and not section.bullets and not section.body.strip() and not section.callout:
        _para(document, "(Sección sin contenido)", 10, pp.muted, pp.body_font, italic=True, space_after=6)
    _add_callout(document, section.callout, pp)


def _add_sheet_section(
    document,
    sheet: SheetModel,
    palette: Palette,
    pp: Palette,
    session_dir: Path,
    number: int,
) -> None:
    title = sheet.title or sheet.name
    _add_section_heading(document, title, pp, page_break=True, number=number)
    if sheet.subtitle:
        _para(document, sheet.subtitle, 10.5, pp.muted, pp.body_font, italic=True, space_after=8, keep_with_next=True)
    if sheet.headers:
        try:
            computed = evaluate_sheet(sheet)
        except Exception:
            computed = [list(r) for r in sheet.rows]
        rows: list[list[str]] = []
        for r_idx, row in enumerate(computed):
            fmt_row: list[str] = []
            for c_idx, value in enumerate(row):
                header = sheet.headers[c_idx] if c_idx < len(sheet.headers) else ""
                fmt = sheet.column_formats.get(header, "text")
                fmt_row.append(cell_display(value, fmt))
            rows.append(fmt_row)
        totals = set(sheet.total_rows)
        display_rows: list[list[str]] = []
        total_indices: set[int] = set()
        for r_idx, row in enumerate(rows[:28]):
            display_rows.append(row)
            if r_idx in totals:
                total_indices.add(r_idx + 1)  # +1 por la cabecera
        # Resaltar filas de totales: se marca mediante tabla auxiliar (cabecera = fila 0)
        table_data = TableData(headers=list(sheet.headers), rows=display_rows)
        _add_data_table_with_totals(document, table_data, pp, total_indices, len(rows))
        chart = resolve_sheet_chart(sheet)
        if chart is not None:
            name = f"sheet_{number}"
            out = session_dir / "charts" / f"{name}.png"
            rendered = render_chart_png(chart, palette, out, width=9.2, height=4.9, dpi=170)
            if rendered and os.path.exists(rendered):
                _spacer(document, 4)
                p = document.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_after = Pt(3)
                p.add_run().add_picture(rendered, width=Cm(15.8))
                if chart.title:
                    _para(document, chart.title, 8.6, pp.muted, pp.body_font, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)
    else:
        _para(document, "(Hoja sin datos)", 10, pp.muted, pp.body_font, italic=True, space_after=6)


def _add_data_table_with_totals(document, table_data: TableData, pp: Palette, total_row_numbers: set[int], total_rows_all: int) -> None:
    """Como _add_data_table pero con resaltado de filas de totales por número de fila de tabla (1 = primera fila de datos)."""
    headers = list(table_data.headers)
    rows = [list(r) for r in table_data.rows]
    ncols = len(headers)
    if ncols == 0:
        return
    for r in rows:
        while len(r) < ncols:
            r.append("")
    widths = _display_col_widths(headers, rows, CONTENT_W)
    table = document.add_table(rows=len(rows) + 1, cols=ncols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_col_widths(table, widths)
    font_size = 9.4 if len(rows) <= 8 else (8.7 if len(rows) <= 15 else 8.1)
    header_row = table.rows[0]
    _set_row_height(header_row, 0.7)
    for c in range(ncols):
        cell = table.cell(0, c)
        _shade_cell(cell, pp.primary)
        _cell_margins(cell, top=0.1, left=0.14, bottom=0.1, right=0.14)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _cell_text(cell, [(str(headers[c]), font_size, pp.on_primary, True, False)])
        _cell_borders(
            cell,
            top=("single", pp.primary, 4),
            left=("single", pp.primary, 4),
            bottom=("single", pp.primary, 4),
            right=("single", pp.primary, 4),
        )
    for r_idx, row in enumerate(rows, start=1):
        is_total = r_idx in total_row_numbers
        fill = pp.surface if (is_total or r_idx % 2 == 1) else pp.surface_alt
        tr = table.rows[r_idx]
        _set_row_height(tr, 0.46)
        for c in range(ncols):
            cell = table.cell(r_idx, c)
            _shade_cell(cell, fill)
            _cell_margins(cell, top=0.06, left=0.14, bottom=0.06, right=0.14)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            value = str(row[c]) if c < len(row) else ""
            _cell_text(cell, [(value, font_size, pp.text, is_total, False)])
            _cell_borders(
                cell,
                top=("single", pp.accent if is_total else pp.border, 12 if is_total else 4),
                left=("single", pp.border, 4),
                bottom=("single", pp.border, 4),
                right=("single", pp.border, 4),
            )
    _spacer(document, 3)
    if total_rows_all > len(rows):
        _para(
            document,
            f"Se muestran las primeras {len(rows)} filas de {total_rows_all}. El libro .xlsx contiene la hoja completa con fórmulas.",
            8.6,
            pp.muted,
            pp.body_font,
            italic=True,
            space_after=6,
        )


# ---------------------------------------------------------------------------
# API pública
# ---------------------------------------------------------------------------


def build_docx(doc_model: DocumentModel, out_path: str, session_dir: str | Path | None = None) -> str:
    """Genera un informe .docx editable y devuelve la ruta."""
    global BENCH_FONT
    doc = doc_model.normalized()
    palette, from_template = resolve_document_palette(doc)
    if not from_template:
        palette = get_palette(doc.palette)
    pp = print_palette(palette)
    BENCH_FONT = palette.body_font or "Calibri"

    session = Path(session_dir) if session_dir else Path(os.environ.get("TEMP", ".")) / "DocuStudioPro" / "tmp_docx"
    session.mkdir(parents=True, exist_ok=True)

    document, _used_template = _open_document(doc)
    _configure_page(document)
    _set_header_footer(document, doc, pp)

    # Estilo Normal coherente (sin plantilla o con plantilla: hereda y ajusta color/tamaño)
    try:
        normal = document.styles["Normal"]
        normal.font.name = palette.body_font or "Calibri"
        normal.font.size = Pt(10.5)
        normal.font.color.rgb = _rgb(pp.text)
        r_pr = normal.element.get_or_add_rPr()
        r_fonts = r_pr.get_or_add_rFonts()
        r_fonts.set(qn("w:eastAsia"), palette.body_font or "Calibri")
        r_fonts.set(qn("w:cs"), palette.body_font or "Calibri")
    except Exception:
        pass

    sections = effective_sections(doc)
    body_sections = [s for s in sections if s.kind != "cover"]
    has_cover = any(s.kind == "cover" for s in sections) or bool(doc.title)

    # Portada (también si el documento no trae sección de portada)
    if has_cover:
        _add_cover(document, doc, palette)
    elif doc.subtitle:
        _para(document, doc.subtitle, 11, pp.muted, pp.body_font, italic=True, space_after=8)

    # Si solo hay portada, mostrar algo de contenido
    if not body_sections and not doc.sheets:
        if has_cover:
            _para(
                document,
                "Este documento todavía no tiene secciones de contenido. Añádelas en el Editor de DocuStudio Pro.",
                10.5,
                pp.muted,
                pp.body_font,
                italic=True,
                space_before=12,
                page_break_before=True,
            )
        else:
            _add_section_heading(document, doc.title, pp, number=1)
            _para(document, "Documento sin contenido todavía.", 10, pp.muted, pp.body_font, italic=True)
        out = Path(out_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        document.save(str(out))
        return str(out)

    # Índice
    toc_entries: list[tuple[str, str]] = []
    for s in body_sections:
        label = {"closing": "Cierre", "quote": "Cita", "metrics": "Métricas", "table": "Tabla", "chart": "Gráfico"}.get(s.kind, "")
        toc_entries.append((label, s.title or "Sección"))
    for sheet in doc.sheets:
        toc_entries.append((f"Hoja Excel · {sheet.name}", sheet.title or sheet.name))
    if toc_entries:
        _add_toc(document, doc, pp, toc_entries)

    active_style = get_style(doc.palette)
    number = 0
    first_after_toc = True
    for idx, section in enumerate(body_sections, start=1):
        number += 1
        _render_section(
            document,
            section,
            doc,
            palette,
            pp,
            session,
            number,
            page_break=False,
            index=idx,
            style=active_style,
        )
        first_after_toc = False

    for sheet in doc.sheets:
        number += 1
        _add_sheet_section(document, sheet, palette, pp, session, number)

    # Propiedades
    try:
        props = document.core_properties
        props.title = doc.title
        props.author = doc.author or doc.company or "DocuStudio Pro"
        props.subject = doc.subtitle
        props.comments = "Generado con DocuStudio Pro"
    except Exception:
        pass

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(out))
    return str(out)
