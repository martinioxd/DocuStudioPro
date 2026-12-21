"""A4 report PDF builder."""

from __future__ import annotations

import os

from pathlib import Path
from typing import Any

from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import (
    BaseDocTemplate,
    Flowable,
    Frame,
    HRFlowable,
    Image as RLImage,
    KeepTogether,
    NextPageTemplate,
    PageBreak,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)

from core.charts import render_chart_png, resolve_sheet_chart
from core.formula_eval import cell_display, evaluate_sheet
from core.models import ChartSpec, DocumentModel, Section, SheetModel, TableData
from core.palettes import Palette, get_style, print_palette
from core.pdf.styles import (
    _apply_min_widths,
    _c,
    _fonts,
    _image_size,
    _looks_numeric,
    _markup,
    _report_styles,
    _safe,
    safe_short,
)
from core.pptx_builder import effective_sections

def _report_table(
    table_data: TableData,
    pp: Palette,
    body: dict[str, ParagraphStyle],
    avail: float,
    font_scale: float = 1.0,
    bold_rows: set[int] | None = None,
    max_rows: int = 32,
) -> tuple[Table | None, int]:
    headers = list(table_data.headers)
    rows = [list(r) for r in table_data.rows]
    ncols = len(headers)
    if ncols == 0:
        return None, 0
    truncated = len(rows) > max_rows
    shown = rows[:max_rows]
    for r in shown:
        while len(r) < ncols:
            r.append("")
    weights: list[float] = []
    for c in range(ncols):
        lengths = [len(str(headers[c]))] + [len(str(r[c])) for r in shown[:20]]
        weights.append(max(4.0, min(36.0, float(max(lengths)))) + 2.0)
    total_w = sum(weights) or 1.0
    widths = _apply_min_widths([avail * wt / total_w for wt in weights], avail, 2.0 * cm)
    bold_rows = bold_rows or set()

    def scaled(style: ParagraphStyle, size: float, leading: float) -> ParagraphStyle:
        return ParagraphStyle(
            style.name + f"_{int(size * 100)}",
            parent=style,
            fontSize=size,
            leading=leading,
        )

    head_l = body["cell_head"]
    head_r = body["cell_head_r"]
    cell_l = scaled(body["cell"], 9.0 * font_scale, 12.0 * font_scale)
    cell_r = scaled(body["cell_r"], 9.0 * font_scale, 12.0 * font_scale)
    cell_b = scaled(body["cell_bold"], 9.0 * font_scale, 12.0 * font_scale)
    cell_br = scaled(body["cell_bold_r"], 9.0 * font_scale, 12.0 * font_scale)

    data: list[list[Any]] = []
    header_cells: list[Any] = []
    for c, h in enumerate(headers):
        numeric_col = all(_looks_numeric(r[c]) or not str(r[c]).strip() for r in shown) if shown else False
        header_cells.append(Paragraph(_markup(h), head_r if numeric_col else head_l))
    data.append(header_cells)
    for r_idx, row in enumerate(shown, start=1):
        is_bold = r_idx in bold_rows or (r_idx == len(shown) and any(k in str(row[0]).upper() for k in ("TOTAL", "PROMEDIO", "MEDIA", "SUMA")))
        cells: list[Any] = []
        for c in range(ncols):
            value = str(row[c])
            numeric = _looks_numeric(value)
            if numeric:
                style = cell_br if is_bold else cell_r
            else:
                style = cell_b if is_bold else cell_l
            cells.append(Paragraph(_markup(value), style))
        data.append(cells)

    table = Table(data, colWidths=widths, repeatRows=1)
    commands: list[tuple[Any, ...]] = [
        ("BACKGROUND", (0, 0), (-1, 0), _c(pp.primary)),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 4.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
        ("LINEBELOW", (0, 0), (-1, -1), 0.4, _c(pp.border)),
        ("LINEBELOW", (0, 0), (-1, 0), 1.1, _c(pp.accent)),
    ]
    for r_idx in range(1, len(data)):
        bg = pp.surface if r_idx % 2 == 1 else pp.surface_alt
        if (pp.surface or "").lower() == (pp.bg or "").lower():
            bg = pp.surface if r_idx % 2 == 1 else pp.surface_alt
        if r_idx in bold_rows:
            bg = pp.surface
        commands.append(("BACKGROUND", (0, r_idx), (-1, r_idx), _c(bg)))
    table.setStyle(TableStyle(commands))
    return table, len(rows)


def _report_section_flowables(
    section: Section,
    doc: DocumentModel,
    palette: Palette,
    pp: Palette,
    fonts: dict[str, str],
    fonts_p: dict[str, str],
    cov: dict[str, ParagraphStyle],
    body: dict[str, ParagraphStyle],
    session: Path,
    number: int,
    avail: float,
    index: int,
) -> list[Flowable]:
    items: list[Flowable] = []
    kind = section.kind
    if kind == "cover":
        return items
    active_style = get_style(doc.palette)
    title = _safe(section.title or ("Cierre" if kind == "closing" else "Sección"))
    if active_style.numbered_sections:
        heading_markup = f'<font color="{pp.accent}">{number}.</font> {_markup(section.title or "Sección")}'
    else:
        heading_markup = f'<font color="{pp.accent}">{number:02d}&nbsp;&nbsp;&nbsp;</font>{_markup(section.title or "Sección")}'
    items.append(Paragraph(heading_markup, body["h"]))
    items.append(HRFlowable(width="100%", thickness=1.1, color=_c(pp.accent), spaceBefore=2, spaceAfter=9))
    if section.subtitle:
        items.append(Paragraph(_markup(section.subtitle), body["sub"]))

    if kind == "quote":
        quote = section.title or section.body
        items.append(Spacer(1, 6))
        items.append(Paragraph(f"ÔÇ£{_markup(quote)}ÔÇØ", body["quote"]))
        items.append(HRFlowable(width="22%", thickness=1.6, color=_c(pp.accent), spaceBefore=2, spaceAfter=8, hAlign="CENTER"))
        if section.subtitle:
            items.append(Paragraph(_markup("ÔÇö " + section.subtitle), body["quote_author"]))
        if section.callout:
            items.append(_report_callout(section.callout, pp, body, avail))
        return items

    # Imagen
    if section.image and os.path.exists(section.image):
        img_flow = _report_image_flowable(section.image, avail, max_h_cm=10.8)
        if img_flow is not None:
            items.append(Spacer(1, 4))
            items.append(img_flow)
            if section.image_caption:
                items.append(Paragraph(_markup(section.image_caption), body["caption_c"]))

    # M├®tricas
    if section.metrics:
        metrics = section.metrics[:4]
        n = len(metrics)
        gap_cm = 0.22
        col_w = (avail - (n - 1) * gap_cm * cm) / n
        cells = []
        for i, metric in enumerate(metrics):
            val_style = body["metric_val_alt"] if i % 2 else body["metric_val"]
            value = _safe(str(metric.get("value", "")))
            inner = [Paragraph(_markup(value), val_style), Paragraph(_markup(str(metric.get("label", ""))), body["metric_lbl"])]
            cells.append(inner)
        mtable = Table([cells], colWidths=[col_w] * n)
        cmds: list[tuple[Any, ...]] = [
            ("BACKGROUND", (0, 0), (-1, -1), _c(pp.surface)),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ("TOPPADDING", (0, 0), (-1, -1), 12),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 12),
        ]
        for i in range(n):
            cmds.append(("LINEABOVE", (i, 0), (i, 0), 2.4, _c(pp.accent if i % 2 else pp.primary)))
            if i > 0:
                cmds.append(("LINEBEFORE", (i, 0), (i, 0), 5, _c(pp.bg)))
        mtable.setStyle(TableStyle(cmds))
        items.append(Spacer(1, 4))
        items.append(mtable)
        items.append(Spacer(1, 8))

    # Bullets
    if section.bullets:
        for bullet in section.bullets[:3]:
            items.append(Paragraph(_markup(bullet), body["bullet"], bulletText="ÔÇó"))

    # Cuerpo
    if section.body.strip():
        paragraphs = [p.strip() for p in section.body.replace("\r\n", "\n").split("\n") if p.strip()]
        for para in paragraphs:
            items.append(Paragraph(_markup(para), body["body"]))

    # Bloque de código
    if section.code.strip():
        items.append(_report_code_block(section.code, section.code_lang, pp, body, avail))

    # Tabla
    if section.table and section.table.headers:
        t, total_rows = _report_table(section.table, pp, body, avail)
        if t is not None:
            items.append(Spacer(1, 4))
            items.append(t)
            items.append(Spacer(1, 5))
            if section.table.caption:
                items.append(Paragraph(_markup(section.table.caption), body["caption"]))
            elif total_rows > 32:
                items.append(Paragraph(f"Se muestran las primeras 32 filas de {total_rows}.", body["caption"]))

    # Gr├ífico
    if section.chart is not None and section.chart.categories and section.chart.series:
        out = session / "charts" / f"pdf_report_{index}.png"
        rendered = render_chart_png(section.chart, palette, out, width=9.3, height=4.9, dpi=170)
        if rendered and os.path.exists(rendered):
            width_pt = min(avail, 16.0 * cm)
            height_pt = width_pt * 4.9 / 9.3
            if height_pt > 10.5 * cm:
                height_pt = 10.5 * cm
                width_pt = height_pt * 9.3 / 4.9
            items.append(Spacer(1, 4))
            items.append(RLImage(rendered, width=width_pt, height=height_pt, hAlign="CENTER"))
            if section.chart.title:
                items.append(Paragraph(_markup(section.chart.title), body["caption_c"]))

    # Llamada
    if section.callout:
        items.append(_report_callout(section.callout, pp, body, avail))
    items.append(Spacer(1, 8))
    return items


def _report_code_block(
    code: str,
    code_lang: str,
    pp: Palette,
    body: dict[str, ParagraphStyle],
    avail: float,
) -> Table:
    from reportlab.platypus import Preformatted

    mono_style = ParagraphStyle(
        "DocuCode",
        parent=body["body"],
        fontName="Courier",
        fontSize=8.3,
        leading=11.0,
        textColor=_c(pp.text),
    )
    rows: list[list[Any]] = []
    if code_lang:
        rows.append([Paragraph(f'<font color="{pp.accent}"><b>{_markup(code_lang.upper())}</b></font>', body["caption"])])
    rows.append([Preformatted(code.rstrip(), mono_style)])
    t = Table(rows, colWidths=[avail])
    t.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), _c(pp.surface)),
                ("LINEBEFORE", (0, 0), (0, -1), 2.4, _c(pp.primary)),
                ("BOX", (0, 0), (-1, -1), 0.5, _c(pp.border)),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("RIGHTPADDING", (0, 0), (-1, -1), 10),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )
    return t


def _report_callout(text: str, pp: Palette, body: dict[str, ParagraphStyle], avail: float) -> Table:
    inner = Paragraph(_markup(text), body["callout"])
    t = Table([[inner]], colWidths=[avail])
    t.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), _c(pp.surface)),
                ("LINEBEFORE", (0, 0), (0, 0), 2.8, _c(pp.accent)),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("RIGHTPADDING", (0, 0), (-1, -1), 10),
                ("TOPPADDING", (0, 0), (-1, -1), 8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ]
        )
    )
    return t


def _report_image_flowable(path: str, avail: float, max_h_cm: float = 10.5) -> RLImage | None:
    size = _image_size(path)
    if size is None or size[0] < 1 or size[1] < 1:
        return None
    iw, ih = size
    width_pt = min(avail, 15.8 * cm)
    height_pt = width_pt * ih / iw
    max_pt = max_h_cm * cm
    if height_pt > max_pt:
        height_pt = max_pt
        width_pt = height_pt * iw / ih
    try:
        return RLImage(path, width=width_pt, height=height_pt, hAlign="CENTER")
    except Exception:
        return None


def _report_sheet_flowables(
    sheet: SheetModel,
    palette: Palette,
    pp: Palette,
    body: dict[str, ParagraphStyle],
    session: Path,
    number: int,
    avail: float,
    index: int,
) -> list[Flowable]:
    items: list[Flowable] = []
    title = sheet.title or sheet.name
    items.append(Paragraph(f'<font color="{pp.accent}">{number:02d}&nbsp;&nbsp;&nbsp;</font>{_markup(title)}', body["h"]))
    items.append(HRFlowable(width="100%", thickness=1.1, color=_c(pp.accent), spaceBefore=2, spaceAfter=9))
    if sheet.subtitle:
        items.append(Paragraph(_markup(sheet.subtitle), body["sub"]))
    if sheet.headers:
        try:
            computed = evaluate_sheet(sheet)
        except Exception:
            computed = [list(r) for r in sheet.rows]
        display_rows: list[list[str]] = []
        for row in computed:
            display_rows.append(
                [
                    cell_display(value, sheet.column_formats.get(sheet.headers[c] if c < len(sheet.headers) else "", "text"))
                    for c, value in enumerate(row)
                ]
            )
        totals = {r + 1 for r in sheet.total_rows}  # fila 1 = primera fila de datos
        table_data = TableData(headers=list(sheet.headers), rows=display_rows[:28])
        font_scale = 1.0 if len(display_rows) <= 8 else (0.92 if len(display_rows) <= 15 else 0.86)
        t, total_rows = _report_table(table_data, pp, body, avail, font_scale=font_scale, bold_rows=totals, max_rows=28)
        if t is not None:
            items.append(Spacer(1, 4))
            items.append(t)
            items.append(Spacer(1, 6))
            if total_rows > 28:
                items.append(
                    Paragraph(
                        f"Se muestran las primeras 28 filas de {total_rows}. El libro .xlsx contiene la hoja completa con f├│rmulas y gr├ífico nativo.",
                        body["caption"],
                    )
                )
        chart = resolve_sheet_chart(sheet)
        if chart is not None:
            out = session / "charts" / f"pdf_sheet_{index}.png"
            rendered = render_chart_png(chart, palette, out, width=9.3, height=4.9, dpi=170)
            if rendered and os.path.exists(rendered):
                width_pt = min(avail, 15.8 * cm)
                height_pt = width_pt * 4.9 / 9.3
                items.append(Spacer(1, 4))
                items.append(RLImage(rendered, width=width_pt, height=height_pt, hAlign="CENTER"))
                if chart.title:
                    items.append(Paragraph(_markup(chart.title), body["caption_c"]))
    else:
        items.append(Paragraph("Esta hoja no tiene datos todav├¡a.", body["body"]))
    items.append(Spacer(1, 8))
    return items


def _export_report_pdf(doc: DocumentModel, out_path: str, palette: Palette, session: Path) -> str:
    pp = print_palette(palette)
    cov, body, fonts, fonts_p = _report_styles(palette, pp)
    avail = A4[0] - 2 * 1.9 * cm  # 17.2 cm

    cover_frame = Frame(
        2.55 * cm,
        3.2 * cm,
        10.55 * cm,
        A4[1] - 6.4 * cm,
        leftPadding=0,
        rightPadding=0,
        topPadding=0,
        bottomPadding=0,
        id="cover",
    )
    body_frame = Frame(
        1.9 * cm,
        1.75 * cm,
        avail,
        A4[1] - 3.75 * cm,
        leftPadding=0,
        rightPadding=0,
        topPadding=0,
        bottomPadding=0,
        id="body",
    )

    def on_page(canv, document):
        canv.saveState()
        if document.page == 1:
            canv.setFillColor(_c(palette.bg))
            canv.rect(0, 0, A4[0], A4[1], fill=1, stroke=0)
            canv.setFillColor(_c(palette.primary))
            canv.rect(0, 0, 0.45 * cm, A4[1], fill=1, stroke=0)
            panel_x = A4[0] - 3.4 * cm
            canv.setFillColor(_c(palette.surface))
            canv.rect(panel_x, 0, 3.4 * cm, A4[1], fill=1, stroke=0)
            canv.setFillColor(_c(palette.surface_alt))
            canv.circle(A4[0] - 1.2 * cm, A4[1] - 6.2 * cm, 1.55 * cm, fill=1, stroke=0)
            canv.setFillColor(_c(palette.primary if not palette.is_dark else palette.surface_alt))
            canv.circle(A4[0] - 0.9 * cm, 5.0 * cm, 0.95 * cm, fill=1, stroke=0)
            canv.setFillColor(_c(palette.accent))
            canv.rect(A4[0] - 2.8 * cm, 3.75 * cm, 0.9 * cm, 0.12 * cm, fill=1, stroke=0)
            canv.setFillColor(_c(palette.primary))
            canv.rect(A4[0] - 2.8 * cm, 3.5 * cm, 0.55 * cm, 0.12 * cm, fill=1, stroke=0)
        else:
            # Cabecera
            canv.setFont(fonts_p["body"], 8.4)
            canv.setFillColor(_c(pp.muted))
            canv.drawString(1.9 * cm, A4[1] - 1.12 * cm, safe_short(doc.title, 92))
            canv.setStrokeColor(_c(pp.border))
            canv.setLineWidth(0.5)
            canv.line(1.9 * cm, A4[1] - 1.3 * cm, A4[0] - 1.9 * cm, A4[1] - 1.3 * cm)
            # Pie
            left = "  ┬À  ".join(x for x in (doc.title, doc.company) if x)
            canv.setFont(fonts_p["body"], 8.0)
            canv.setFillColor(_c(pp.muted))
            canv.drawString(1.9 * cm, 1.0 * cm, safe_short(left, 100))
            canv.drawRightString(A4[0] - 1.9 * cm, 1.0 * cm, f"P├ígina {max(1, document.page - 1)}")
        canv.restoreState()

    doc_template = BaseDocTemplate(
        str(out_path),
        pagesize=A4,
        leftMargin=1.9 * cm,
        rightMargin=1.9 * cm,
        topMargin=1.75 * cm,
        bottomMargin=1.75 * cm,
        title=_safe(doc.title)[:140] or "Documento",
        author=_safe(doc.author or doc.company or "DocuStudio Pro")[:120],
        subject=_safe(doc.subtitle)[:200],
        creator="DocuStudio Pro",
    )
    doc_template.addPageTemplates(
        [
            PageTemplate(id="cover", frames=[cover_frame], onPage=on_page),
            PageTemplate(id="body", frames=[body_frame], onPage=on_page),
        ]
    )

    story: list[Flowable] = []
    # ----- Portada -----
    focus_tag = {
        "presentation": "PRESENTACI├ôN",
        "report": "INFORME EJECUTIVO",
        "spreadsheet": "MODELO FINANCIERO",
        "pack": "DOCUMENTO EJECUTIVO",
    }.get(doc.focus, "DOCUMENTO")
    story.append(Spacer(1, 2.0 * cm))
    story.append(Paragraph(_markup(focus_tag), cov["tag"]))
    story.append(Paragraph(_markup((doc.title or "Documento sin t├¡tulo")[:150]), cov["title"]))
    story.append(HRFlowable(width="38%", thickness=2.2, color=_c(palette.accent), spaceBefore=2, spaceAfter=13, hAlign="LEFT"))
    if doc.subtitle:
        story.append(Paragraph(_markup(doc.subtitle[:340]), cov["subtitle"]))
    meta_lines: list[str] = []
    if doc.author and doc.company:
        meta_lines.append(f"{doc.author}  ┬À  {doc.company}")
    elif doc.author:
        meta_lines.append(doc.author)
    elif doc.company:
        meta_lines.append(doc.company)
    second = "  ┬À  ".join(x for x in (f"Cliente: {doc.client}" if doc.client else "", doc.date) if x)
    if second:
        meta_lines.append(second)
    if meta_lines:
        story.append(Spacer(1, 0.7 * cm))
        for line in meta_lines:
            story.append(Paragraph(_markup(line[:180]), cov["meta"]))
    story.append(NextPageTemplate("body"))
    story.append(PageBreak())

    # ----- Cuerpo -----
    sections = effective_sections(doc)
    body_sections = [s for s in sections if s.kind != "cover"]
    toc_entries: list[str] = []
    for s in body_sections:
        toc_entries.append(s.title or "Secci├│n")
    for sheet in doc.sheets:
        toc_entries.append(f"Hoja Excel ┬À {sheet.title or sheet.name}")

    if not body_sections and not doc.sheets:
        story.append(Paragraph(_markup(doc.title), body["h"]))
        story.append(HRFlowable(width="100%", thickness=1.1, color=_c(pp.accent), spaceBefore=2, spaceAfter=9))
        story.append(Paragraph(_markup("Este documento todav├¡a no tiene contenido. A├▒ade secciones en el Editor de DocuStudio Pro y vuelve a exportar."), body["body"]))
    else:
        if len(toc_entries) >= 2:
            story.append(Paragraph("Contenido", body["toc_h"]))
            story.append(HRFlowable(width="100%", thickness=1.1, color=_c(pp.accent), spaceBefore=2, spaceAfter=12))
            for i, entry in enumerate(toc_entries, start=1):
                story.append(
                    Paragraph(
                        f'<font color="{pp.accent}"><b>{i:02d}</b></font>&nbsp;&nbsp;&nbsp;&nbsp;{_markup(entry)}',
                        body["toc_item"],
                    )
                )
            story.append(PageBreak())
        from reportlab.platypus import KeepTogether

        number = 0
        for idx, section in enumerate(body_sections, start=1):
            number += 1
            sec_flowables = _report_section_flowables(
                section, doc, palette, pp, fonts, fonts_p, cov, body, session, number, avail, idx
            )
            table_rows = len(section.table.rows) if section.table else 0
            short_section = (
                not section.chart
                and not section.image
                and table_rows <= 7
                and len(sec_flowables) <= 14
                and len(section.body) < 650
            )
            if short_section and len(sec_flowables) > 1:
                story.append(KeepTogether(sec_flowables))
            else:
                story.extend(sec_flowables)
        for idx, sheet in enumerate(doc.sheets, start=1):
            number += 1
            sheet_flowables = _report_sheet_flowables(sheet, palette, pp, body, session, number, avail, idx)
            table_rows = len(sheet.rows) if sheet.headers else 0
            if table_rows <= 6 and not (sheet.chart and sheet.chart.series_cols or sheet.chart and sheet.chart.series):
                story.append(KeepTogether(sheet_flowables))
            else:
                story.extend(sheet_flowables)

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc_template.build(story)
    return str(out)


# ---------------------------------------------------------------------------
# API p├║blica
# ---------------------------------------------------------------------------


