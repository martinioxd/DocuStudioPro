"""Generador de presentaciones .pptx editables con python-pptx.

- Diapositivas 16:9 con diseños variados: portada, bullets, imagen lateral,
  imagen a sangre, métricas, tabla, gráfico nativo, cita y cierre.
- Notas del orador en cada diapositiva.
- Gráficos nativos de PowerPoint (editables, no imágenes).
- Soporte de plantilla .pptx propia: conserva temas y patrones, elimina las
  diapositivas de ejemplo y deriva la paleta del tema.
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Emu, Inches, Pt

from core.models import ChartSpec, DocumentModel, Section, TableData
from core.palettes import Palette, darken, get_palette, mix, resolve_document_palette

SLIDE_W = 13.333
SLIDE_H = 7.5
ML = 0.65
MR = 0.65
CONTENT_W = SLIDE_W - ML - MR
FOOTER_Y = 7.04


# ---------------------------------------------------------------------------
# Utilidades de color y texto
# ---------------------------------------------------------------------------


def _rgb(hex_color: str) -> RGBColor:
    from core.palettes import normalize_hex

    return RGBColor.from_string(normalize_hex(hex_color).lstrip("#"))


def _grid_color(palette: Palette) -> str:
    return mix(palette.border, palette.bg, 0.35)


def _title_size(text: str, base: int = 34, minimum: int = 22) -> int:
    length = len((text or "").strip())
    if length <= 42:
        return base
    if length <= 62:
        return max(minimum, base - 4)
    if length <= 85:
        return max(minimum, base - 8)
    return max(minimum, base - 12)


def _set_run(run, text: str, size: float, color: str, font: str, bold: bool = False, italic: bool = False) -> None:
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = font or "Segoe UI"
    run.font.color.rgb = _rgb(color)


def _no_line(shape) -> None:
    try:
        shape.line.fill.background()
    except Exception:
        pass


def _no_shadow(shape) -> None:
    try:
        shape.shadow.inherit = False
    except Exception:
        pass


def _rect(slide, x: float, y: float, w: float, h: float, fill: str, line: str | None = None, rounded: bool = False):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb(fill)
    if line:
        shape.line.color.rgb = _rgb(line)
        shape.line.width = Pt(0.75)
    else:
        _no_line(shape)
    if rounded:
        try:
            shape.adjustments[0] = 0.08
        except Exception:
            pass
    _no_shadow(shape)
    return shape


def _oval(slide, x: float, y: float, w: float, h: float, fill: str, line: str | None = None):
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb(fill)
    if line:
        shape.line.color.rgb = _rgb(line)
        shape.line.width = Pt(0.75)
    else:
        _no_line(shape)
    _no_shadow(shape)
    return shape


def _textbox(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.TOP,
):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    tf.paragraphs[0].alignment = align
    return box, tf


def _write_paragraphs(
    tf,
    lines: list[str],
    size: float,
    color: str,
    font: str,
    bold: bool = False,
    italic: bool = False,
    align=PP_ALIGN.LEFT,
    line_spacing: float = 1.12,
    space_after: float = 4,
    first: bool = True,
):
    """Escribe varias líneas en un text_frame ya creado."""
    for i, text in enumerate(lines):
        if first and i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.alignment = align
        try:
            p.line_spacing = line_spacing
            p.space_after = Pt(space_after)
        except Exception:
            pass
        # Permitir negrita inline **texto**
        parts = _split_bold(text)
        for chunk, is_bold in parts:
            run = p.add_run()
            _set_run(run, chunk, size, color, font, bold or is_bold, italic)


def _split_bold(text: str) -> list[tuple[str, bool]]:
    """Separa 'texto **clave** más' en trozos (texto, es_negrita)."""
    if "**" not in (text or ""):
        return [(text or "", False)]
    parts: list[tuple[str, bool]] = []
    pieces = text.split("**")
    for i, piece in enumerate(pieces):
        if piece:
            parts.append((piece, i % 2 == 1))
    return parts or [("", False)]


def _add_text(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    size: float,
    color: str,
    font: str,
    bold: bool = False,
    italic: bool = False,
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.TOP,
    line_spacing: float = 1.1,
    space_after: float = 0,
):
    box, tf = _textbox(slide, x, y, w, h, align=align, anchor=anchor)
    _write_paragraphs(
        tf,
        (text or "").split("\n"),
        size,
        color,
        font,
        bold=bold,
        italic=italic,
        align=align,
        line_spacing=line_spacing,
        space_after=space_after,
    )
    return box


# ---------------------------------------------------------------------------
# Plantilla y secciones efectivas
# ---------------------------------------------------------------------------


def effective_sections(doc: DocumentModel) -> list[Section]:
    """Secciones a pintar en PPTX/PDF-diapositivas.

    Si el documento solo tiene hojas, se fabrica una portada y una diapositiva
    de tabla por hoja (con sus primeras filas) para que la exportación tenga
    contenido útil.
    """
    if doc.sections:
        return list(doc.sections)
    sections: list[Section] = []
    cover = Section(kind="cover", title=doc.title, subtitle=doc.subtitle)
    sections.append(cover)
    for sheet in doc.sheets:
        rows = [list(r) for r in sheet.rows[:6]]
        table = TableData(headers=list(sheet.headers), rows=rows).normalized() if sheet.headers else None
        sections.append(
            Section(
                kind="table" if table is not None else "content",
                title=sheet.title or sheet.name,
                subtitle=sheet.subtitle,
                body=("" if table is not None else "Esta hoja no tiene datos todavía."),
                table=table,
                notes=f"Hoja «{sheet.name}» del libro de Excel. Exporta el .xlsx para ver fórmulas y gráficos nativos.",
            )
        )
    return sections


def _remove_all_slides(prs) -> None:
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        r_id = sld_id.rId
        try:
            prs.part.drop_rel(r_id)
        except Exception:
            pass
        sld_id_lst.remove(sld_id)


def _pick_layout(prs):
    layouts = list(prs.slide_layouts)
    if not layouts:
        return None
    for layout in layouts:
        if (layout.name or "").strip().lower() == "blank":
            return layout
    for layout in layouts:
        try:
            if len(layout.placeholders) == 0:
                return layout
        except Exception:
            continue
    return layouts[-1]


def _open_presentation(doc: DocumentModel) -> tuple[Any, bool]:
    template = (doc.template_path or "").strip()
    use_template = False
    if template and template.lower().endswith(".pptx") and os.path.exists(template):
        try:
            prs = Presentation(template)
            _remove_all_slides(prs)
            use_template = True
        except Exception as exc:
            raise RuntimeError(
                f"No se pudo abrir la plantilla PowerPoint «{Path(template).name}». "
                "Comprueba que sea un .pptx válido o elige otra."
            ) from exc
    else:
        prs = Presentation()
    # Normalizar a 16:9
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    return prs, use_template


# ---------------------------------------------------------------------------
# Imágenes
# ---------------------------------------------------------------------------


def _image_size(path: str) -> tuple[int, int] | None:
    try:
        from PIL import Image

        with Image.open(path) as img:
            return img.size
    except Exception:
        return None


def _add_picture_cover(slide, path: str, x: float, y: float, w: float, h: float) -> bool:
    size = _image_size(path)
    if size is None or size[0] < 1 or size[1] < 1:
        return False
    try:
        pic = slide.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))
    except Exception:
        return False
    iw, ih = size
    target = w / h
    src = iw / ih
    if src > target:
        excess = 1.0 - target / src
        pic.crop_left = excess / 2
        pic.crop_right = excess / 2
    elif src < target:
        excess = 1.0 - src / target
        pic.crop_top = excess / 2
        pic.crop_bottom = excess / 2
    return True


def _add_picture_contain(slide, path: str, x: float, y: float, w: float, h: float) -> bool:
    size = _image_size(path)
    if size is None or size[0] < 1 or size[1] < 1:
        return False
    iw, ih = size
    src = iw / ih
    box = w / h
    if src > box:
        pw = w
        ph = w / src
    else:
        ph = h
        pw = h * src
    px = x + (w - pw) / 2
    py = y + (h - ph) / 2
    try:
        slide.shapes.add_picture(path, Inches(px), Inches(py), Inches(pw), Inches(ph))
        return True
    except Exception:
        return False


# ---------------------------------------------------------------------------
# Piezas comunes
# ---------------------------------------------------------------------------


def _apply_background(slide, color: str) -> None:
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = _rgb(color)


def _add_notes(slide, notes: str) -> None:
    text = (notes or "").strip()
    if not text:
        return
    try:
        frame = slide.notes_slide.notes_text_frame
        frame.text = text
    except Exception:
        pass


def _add_footer(slide, doc: DocumentModel, palette: Palette, page: int, total: int, dark: bool = False) -> None:
    left = doc.company or doc.title
    if doc.company and doc.title:
        left = f"{doc.title}  ·  {doc.company}"
    if len(left) > 78:
        left = left[:75].rstrip() + "…"
    color = palette.muted
    _add_text(slide, ML, FOOTER_Y, 9.2, 0.26, left, 8.5, color, palette.body_font)
    _add_text(
        slide,
        SLIDE_W - MR - 1.5,
        FOOTER_Y,
        1.5,
        0.26,
        f"{page:02d} / {total:02d}",
        8.5,
        color,
        palette.body_font,
        align=PP_ALIGN.RIGHT,
    )


def _draw_header(slide, section: Section, palette: Palette, top: float = 0.46) -> float:
    """Pinta barra de acento, título y subtítulo. Devuelve Y donde empieza el contenido."""
    font_title = palette.title_font
    font_body = palette.body_font
    _rect(slide, ML, top, 0.85, 0.065, palette.accent)
    title_top = top + 0.16
    title_size = _title_size(section.title, base=33)
    title_h = 0.95 if title_size >= 28 else 1.05
    _add_text(
        slide,
        ML,
        title_top,
        CONTENT_W,
        title_h,
        section.title,
        title_size,
        palette.text,
        font_title,
        bold=True,
        line_spacing=1.02,
    )
    y = title_top + title_h + 0.02
    if section.subtitle:
        _add_text(slide, ML, y, CONTENT_W, 0.4, section.subtitle, 14.5, palette.muted, font_body, line_spacing=1.05)
        y += 0.5
    return y + 0.18


def _callout_box(slide, text: str, palette: Palette, x: float = ML, y: float = 6.06, w: float = CONTENT_W, h: float = 0.76) -> None:
    if not text:
        return
    _rect(slide, x, y, w, h, palette.surface, rounded=True)
    _rect(slide, x, y + 0.1, 0.075, h - 0.2, palette.accent)
    _add_text(
        slide,
        x + 0.28,
        y + 0.08,
        w - 0.5,
        h - 0.16,
        text,
        12.5,
        palette.text,
        palette.body_font,
        bold=True,
        anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.02,
    )


def _bullets_block(
    slide,
    bullets: list[str],
    palette: Palette,
    x: float,
    y: float,
    w: float,
    bottom: float,
    base_size: float = 22,
) -> None:
    if not bullets:
        return
    bullets = bullets[:3]
    avail = max(0.6, bottom - y)
    count = max(len(bullets), 2)
    row_h = min(1.02, avail / count - 0.1)
    row_h = max(0.45, row_h)
    size = base_size
    if row_h < 0.72:
        size = min(size, 17)
    elif row_h < 0.86:
        size = min(size, 19)
    for i, bullet in enumerate(bullets):
        ry = y + i * (row_h + 0.12)
        dot = 0.14
        _rect(slide, x, ry + 0.13, dot, dot, palette.primary if i % 2 == 0 else palette.accent, rounded=False)
        _add_text(
            slide,
            x + 0.34,
            ry,
            w - 0.34,
            row_h,
            bullet,
            size,
            palette.text,
            palette.body_font,
             bold=False,
            anchor=MSO_ANCHOR.TOP,
            line_spacing=1.03,
        )


def _body_block(
    slide,
    text: str,
    palette: Palette,
    x: float,
    y: float,
    w: float,
    h: float,
    base_size: float = 18,
    muted: bool = False,
) -> None:
    if not text:
        return
    paragraphs = [p.strip() for p in text.split("\n") if p.strip()]
    length = len(text)
    size = base_size
    if length > 700:
        size = base_size - 4
    elif length > 420:
        size = base_size - 2
    _add_text(
        slide,
        x,
        y,
        w,
        h,
        "\n".join(paragraphs),
        max(10.5, size),
        palette.muted if muted else palette.text,
        palette.body_font,
        line_spacing=1.16,
        space_after=5,
    )


# ---------------------------------------------------------------------------
# Layouts
# ---------------------------------------------------------------------------


def _slide_cover(prs, doc: DocumentModel, palette: Palette, use_template_bg: bool, title: str, subtitle: str) -> Any:
    slide = prs.slides.add_slide(_pick_layout(prs))
    if not use_template_bg:
        _apply_background(slide, palette.bg)
    # Panel decorativo a la derecha
    _rect(slide, 9.55, 0, SLIDE_W - 9.55, SLIDE_H, palette.surface)
    _oval(slide, 10.55, 0.75, 3.4, 3.4, palette.surface_alt)
    _oval(slide, 11.55, 3.7, 2.3, 2.3, palette.primary if not palette.is_dark else palette.surface_alt)
    _rect(slide, 10.4, 6.05, 1.5, 0.09, palette.accent)
    _rect(slide, 10.4, 5.72, 0.95, 0.09, palette.primary)

    _rect(slide, 0, 0, 0.22, SLIDE_H, palette.primary)
    ex = ML
    _rect(slide, ex, 1.72, 0.95, 0.075, palette.accent)
    title_size = _title_size(title, base=46, minimum=30)
    _add_text(slide, ex, 1.96, 8.35, 2.1, title, title_size, palette.text, palette.title_font, bold=True, line_spacing=1.0)
    y = 4.2
    if subtitle:
        sub_size = 18 if len(subtitle) <= 110 else 15.5
        _add_text(slide, ex, y, 8.2, 0.9, subtitle, sub_size, palette.muted, palette.body_font, line_spacing=1.12)
        y += 0.95 if len(subtitle) <= 110 else 1.25
    else:
        y += 0.1
    meta: list[str] = []
    if doc.author:
        meta.append(doc.author)
    if doc.company:
        meta.append(doc.company)
    if doc.client:
        meta.append(f"Cliente: {doc.client}")
    if doc.date:
        meta.append(doc.date)
    if meta:
        _add_text(slide, ex, max(y, 5.55), 8.3, 0.9, "  ·  ".join(meta), 11.5, palette.muted, palette.body_font, line_spacing=1.15)
    return slide


def _slide_content(prs, doc: DocumentModel, section: Section, palette: Palette, use_template_bg: bool, page: int, total: int) -> Any:
    slide = prs.slides.add_slide(_pick_layout(prs))
    if not use_template_bg:
        _apply_background(slide, palette.bg)
    top = _draw_header(slide, section, palette)
    bottom = 5.92 if section.callout else 6.86
    has_bullets = bool(section.bullets)
    has_body = bool(section.body.strip())
    has_code = bool(section.code.strip())

    if has_code:
        code_top = top + 0.1
        if has_bullets or has_body:
            upper_h = min(2.0, (bottom - top) * 0.44)
            if has_bullets:
                _bullets_block(slide, section.bullets, palette, ML, top + 0.05, CONTENT_W, top + upper_h)
            elif has_body:
                _body_block(slide, section.body, palette, ML, top + 0.05, CONTENT_W, upper_h, base_size=15)
            code_top = top + upper_h + 0.16
        code_h = max(1.2, bottom - code_top)
        _rect(slide, ML, code_top, CONTENT_W, code_h, palette.surface, line=palette.border, rounded=True)
        _rect(slide, ML, code_top + 0.12, 0.07, code_h - 0.24, palette.primary)
        mono = getattr(palette, "mono_font", "Consolas") or "Consolas"
        label = f"[{section.code_lang.upper()}]\n" if section.code_lang else ""
        _add_text(
            slide,
            ML + 0.24,
            code_top + 0.14,
            CONTENT_W - 0.44,
            code_h - 0.28,
            label + section.code.strip(),
            12.5,
            palette.text,
            mono,
        )
    elif has_bullets:
        body_h = 0.0
        if has_body and (bottom - top) > 2.4:
            body_h = min(1.05, (bottom - top) * 0.3)
        bullets_bottom = bottom - (body_h + 0.12 if body_h else 0)
        _bullets_block(slide, section.bullets, palette, ML, top + 0.05, CONTENT_W, bullets_bottom)
        if has_body:
            _body_block(slide, section.body, palette, ML, bottom - body_h + 0.05, CONTENT_W, body_h, base_size=14.5, muted=True)
    elif has_body:
        _body_block(slide, section.body, palette, ML, top + 0.1, CONTENT_W, bottom - top - 0.1, base_size=19)
    _callout_box(slide, section.callout, palette)
    _add_footer(slide, doc, palette, page, total)
    return slide


def _slide_image_right(prs, doc: DocumentModel, section: Section, palette: Palette, use_template_bg: bool, page: int, total: int) -> Any:
    slide = prs.slides.add_slide(_pick_layout(prs))
    if not use_template_bg:
        _apply_background(slide, palette.bg)
    top = _draw_header(slide, section, palette)
    img_x, img_w = 7.35, SLIDE_W - MR - 7.35
    img_y = 1.62
    caption_h = 0.34 if section.image_caption else 0.0
    img_h = 6.86 - caption_h - img_y
    _rect(slide, img_x - 0.04, img_y - 0.04, img_w + 0.08, img_h + 0.08, palette.surface, rounded=True)
    ok = False
    if section.image and os.path.exists(section.image):
        ok = _add_picture_contain(slide, section.image, img_x + 0.1, img_y + 0.1, img_w - 0.2, img_h - 0.2)
    if not ok:
        _add_text(
            slide,
            img_x + 0.3,
            img_y + img_h / 2 - 0.2,
            img_w - 0.6,
            0.4,
            "Espacio reservado para imagen",
            11,
            palette.muted,
            palette.body_font,
            align=PP_ALIGN.CENTER,
        )
    if section.image_caption:
        _add_text(slide, img_x, img_y + img_h + 0.08, img_w, 0.28, section.image_caption, 9.5, palette.muted, palette.body_font, italic=True)

    left_w = img_x - ML - 0.45
    col_bottom = 6.86
    callout_present = bool(section.callout)
    content_bottom = col_bottom
    if callout_present:
        _rect(slide, ML, col_bottom - 0.86, left_w, 0.82, palette.surface, rounded=True)
        _rect(slide, ML, col_bottom - 0.76, 0.07, 0.62, palette.accent)
        _add_text(
            slide,
            ML + 0.24,
            col_bottom - 0.78,
            left_w - 0.42,
            0.66,
            section.callout,
            11.5,
            palette.text,
            palette.body_font,
            bold=True,
            anchor=MSO_ANCHOR.MIDDLE,
            line_spacing=1.02,
        )
        content_bottom = col_bottom - 1.0
    if section.bullets:
        _bullets_block(slide, section.bullets, palette, ML, top + 0.05, left_w, content_bottom, base_size=19)
    elif section.body:
        _body_block(slide, section.body, palette, ML, top + 0.05, left_w, content_bottom - top, base_size=16)
    _add_footer(slide, doc, palette, page, total)
    return slide


def _slide_image_full(prs, doc: DocumentModel, section: Section, palette: Palette, use_template_bg: bool, page: int, total: int) -> Any:
    slide = prs.slides.add_slide(_pick_layout(prs))
    if not use_template_bg:
        _apply_background(slide, palette.bg)
    panel_w = 5.75
    ok = False
    if section.image and os.path.exists(section.image):
        ok = _add_picture_cover(slide, section.image, panel_w, 0, SLIDE_W - panel_w, SLIDE_H)
    if not ok:
        _rect(slide, panel_w, 0, SLIDE_W - panel_w, SLIDE_H, palette.surface_alt)
        _add_text(
            slide,
            panel_w + 1.0,
            SLIDE_H / 2 - 0.2,
            SLIDE_W - panel_w - 2.0,
            0.4,
            "Espacio reservado para imagen",
            11,
            palette.muted,
            palette.body_font,
            align=PP_ALIGN.CENTER,
        )
    _rect(slide, 0, 0, panel_w, SLIDE_H, palette.surface)
    _rect(slide, 0, 0, 0.14, SLIDE_H, palette.primary)
    tx = 0.62
    tw = panel_w - tx - 0.45
    _rect(slide, tx, 0.72, 0.8, 0.065, palette.accent)
    title_size = _title_size(section.title, base=30, minimum=21)
    title_h = 1.45
    _add_text(slide, tx, 0.92, tw, title_h, section.title, title_size, palette.text, palette.title_font, bold=True, line_spacing=1.02)
    y = 0.92 + title_h + 0.05
    if section.subtitle:
        _add_text(slide, tx, y, tw, 0.62, section.subtitle, 13.5, palette.muted, palette.body_font, line_spacing=1.08)
        y += 0.66
    callout_h = 0.0
    if section.callout:
        callout_h = 1.05
        cy = 6.86 - callout_h
        _rect(slide, tx, cy, tw, callout_h - 0.1, palette.bg if not palette.is_dark else palette.surface_alt, rounded=True)
        _rect(slide, tx, cy + 0.1, 0.07, callout_h - 0.3, palette.accent)
        _add_text(
            slide,
            tx + 0.22,
            cy + 0.08,
            tw - 0.38,
            callout_h - 0.28,
            section.callout,
            12,
            palette.text,
            palette.body_font,
            bold=True,
            anchor=MSO_ANCHOR.MIDDLE,
            line_spacing=1.02,
        )
    bottom = 6.86 - callout_h - (0.12 if callout_h else 0)
    if section.bullets:
        _bullets_block(slide, section.bullets, palette, tx, y + 0.12, tw, bottom, base_size=19)
    elif section.body:
        _body_block(slide, section.body, palette, tx, y + 0.12, tw, bottom - y - 0.12, base_size=14.5)
    if section.image_caption:
        _add_text(slide, panel_w + 0.25, SLIDE_H - 0.42, SLIDE_W - panel_w - 0.5, 0.28, section.image_caption, 9, "#FFFFFF", palette.body_font, italic=True, align=PP_ALIGN.RIGHT)
    # Pie dentro del panel
    _add_text(slide, tx, FOOTER_Y, 2.8, 0.26, doc.title[:44], 8.5, palette.muted, palette.body_font)
    _add_text(slide, panel_w - 1.25, FOOTER_Y, 0.9, 0.26, f"{page:02d} / {total:02d}", 8.5, palette.muted, palette.body_font, align=PP_ALIGN.RIGHT)
    return slide


def _slide_metrics(prs, doc: DocumentModel, section: Section, palette: Palette, use_template_bg: bool, page: int, total: int) -> Any:
    slide = prs.slides.add_slide(_pick_layout(prs))
    if not use_template_bg:
        _apply_background(slide, palette.bg)
    top = _draw_header(slide, section, palette)
    metrics = section.metrics[:4]
    extra_text = bool(section.bullets or section.body.strip())
    cards_bottom = 4.72 if extra_text else (5.9 if section.callout else 6.86)
    cards_top = top + 0.12
    card_h = max(1.9, min(3.35, cards_bottom - cards_top))
    n = max(1, len(metrics))
    gap = 0.28
    card_w = (CONTENT_W - gap * (n - 1)) / n
    for i, metric in enumerate(metrics):
        cx = ML + i * (card_w + gap)
        _rect(slide, cx, cards_top, card_w, card_h, palette.surface, line=palette.border, rounded=True)
        _rect(slide, cx + 0.22, cards_top + 0.24, 0.55, 0.07, palette.accent if i % 2 else palette.primary)
        value = str(metric.get("value", ""))
        value_size = 38 if len(value) <= 7 else (32 if len(value) <= 11 else 26)
        _add_text(
            slide,
            cx + 0.22,
            cards_top + card_h * 0.28,
            card_w - 0.44,
            card_h * 0.38,
            value,
            value_size,
            palette.primary if not palette.is_dark else palette.primary,
            palette.title_font,
            bold=True,
            anchor=MSO_ANCHOR.TOP,
            line_spacing=1.0,
        )
        _add_text(
            slide,
            cx + 0.22,
            cards_top + card_h * 0.66,
            card_w - 0.44,
            card_h * 0.28,
            str(metric.get("label", "")),
            12.5,
            palette.muted,
            palette.body_font,
            line_spacing=1.05,
        )
    y = cards_bottom + 0.2
    if section.bullets:
        _bullets_block(slide, section.bullets, palette, ML, y, CONTENT_W, 5.95 if section.callout else 6.86, base_size=17)
    elif section.body:
        _body_block(slide, section.body, palette, ML, y, CONTENT_W, (5.95 if section.callout else 6.86) - y, base_size=13.5, muted=True)
    _callout_box(slide, section.callout, palette)
    _add_footer(slide, doc, palette, page, total)
    return slide


def _add_native_table(slide, table: TableData, palette: Palette, x: float, y: float, w: float, max_h: float) -> float:
    """Pinta una tabla nativa. Devuelve la altura usada."""
    headers = table.headers
    rows = table.rows[:12]
    ncols = len(headers)
    if ncols == 0:
        return 0.0
    nrows = len(rows) + 1
    # Pesos por longitud de contenido
    weights: list[float] = []
    for c in range(ncols):
        lengths = [len(str(headers[c]))] + [len(str(r[c])) if c < len(r) else 0 for r in rows]
        longest = max(lengths) if lengths else 4
        weights.append(max(4.0, min(34.0, float(longest))) + 2.0)
    total_w = sum(weights) or 1.0
    col_widths = [w * wt / total_w for wt in weights]
    available = max_h
    if nrows <= 5:
        row_h = min(0.56, available / nrows)
        font_size = 12.5
    elif nrows <= 8:
        row_h = min(0.46, available / nrows)
        font_size = 11.5
    else:
        row_h = min(0.4, available / nrows)
        font_size = 10.5
    row_h = max(0.28, row_h)
    table_h = row_h * nrows
    shape = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y), Inches(w), Inches(table_h))
    tbl = shape.table
    try:
        tbl.first_row = False
        tbl.horz_banding = False
    except Exception:
        pass
    for i, cw in enumerate(col_widths):
        tbl.columns[i].width = Emu(int(Inches(cw)))
    for r in range(nrows):
        tbl.rows[r].height = Emu(int(Inches(row_h)))

    for c in range(ncols):
        cell = tbl.cell(0, c)
        cell.fill.solid()
        cell.fill.fore_color.rgb = _rgb(palette.primary)
        cell.margin_left = Inches(0.09)
        cell.margin_right = Inches(0.09)
        cell.margin_top = Inches(0.03)
        cell.margin_bottom = Inches(0.03)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        _set_run(run, str(headers[c]), font_size, palette.on_primary, palette.body_font, bold=True)

    for r_idx, row in enumerate(rows, start=1):
        fill = palette.bg if r_idx % 2 == 1 else palette.surface
        if palette.surface.lower() == palette.bg.lower():
            fill = palette.surface if r_idx % 2 == 1 else palette.surface_alt
        for c in range(ncols):
            cell = tbl.cell(r_idx, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(fill)
            cell.margin_left = Inches(0.09)
            cell.margin_right = Inches(0.09)
            cell.margin_top = Inches(0.02)
            cell.margin_bottom = Inches(0.02)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            value = str(row[c]) if c < len(row) else ""
            is_num = _looks_numeric(value)
            p.alignment = PP_ALIGN.RIGHT if is_num else PP_ALIGN.LEFT
            run = p.add_run()
            bold = r_idx == len(rows) and any(k in str(row[0]).upper() for k in ("TOTAL", "PROMEDIO", "MEDIA", "SUMA"))
            _set_run(run, value, font_size, palette.text, palette.body_font, bold=bold)
    return table_h


def _looks_numeric(value: str) -> bool:
    raw = (value or "").strip().replace("€", "").replace("$", "").replace("%", "").replace(" ", "")
    if not raw:
        return False
    raw = raw.replace(".", "").replace(",", ".")
    try:
        float(raw)
        return True
    except ValueError:
        return False


def _slide_table(prs, doc: DocumentModel, section: Section, palette: Palette, use_template_bg: bool, page: int, total: int) -> Any:
    slide = prs.slides.add_slide(_pick_layout(prs))
    if not use_template_bg:
        _apply_background(slide, palette.bg)
    top = _draw_header(slide, section, palette)
    y = top + 0.04
    bottom = 5.95 if section.callout else 6.86
    if section.body.strip():
        body_h = 0.62 if len(section.body) < 230 else 0.85
        _body_block(slide, section.body, palette, ML, y, CONTENT_W, body_h, base_size=12.5, muted=True)
        y += body_h + 0.05
    used = 0.0
    if section.table and section.table.headers:
        used = _add_native_table(slide, section.table, palette, ML, y, CONTENT_W, bottom - y)
        if section.table.caption:
            _add_text(slide, ML, y + used + 0.05, CONTENT_W, 0.26, section.table.caption, 9, palette.muted, palette.body_font, italic=True)
    elif section.bullets:
        _bullets_block(slide, section.bullets, palette, ML, y, CONTENT_W, bottom, base_size=19)
    _callout_box(slide, section.callout, palette)
    _add_footer(slide, doc, palette, page, total)
    return slide


def _slide_chart(prs, doc: DocumentModel, section: Section, palette: Palette, use_template_bg: bool, page: int, total: int) -> Any:
    slide = prs.slides.add_slide(_pick_layout(prs))
    if not use_template_bg:
        _apply_background(slide, palette.bg)
    top = _draw_header(slide, section, palette)
    chart = section.chart
    bottom = 5.95 if section.callout else 6.86
    chart_top = top + 0.02
    chart_h = bottom - chart_top
    ok = False
    if chart is not None and chart.categories and chart.series:
        ok = _add_native_chart(slide, chart, palette, ML, chart_top, CONTENT_W, chart_h)
    if not ok:
        _add_text(
            slide,
            ML,
            chart_top + chart_h / 2 - 0.25,
            CONTENT_W,
            0.5,
            "Sin datos para el gráfico",
            13,
            palette.muted,
            palette.body_font,
            align=PP_ALIGN.CENTER,
        )
    if section.bullets:
        # Una línea compacta de bullets bajo el gráfico si hay llamada
        pass
    _callout_box(slide, section.callout, palette)
    _add_footer(slide, doc, palette, page, total)
    return slide


def _add_native_chart(slide, chart_spec: ChartSpec, palette: Palette, x: float, y: float, w: float, h: float) -> bool:
    spec = chart_spec.normalized()
    if not spec.categories or not spec.series:
        return False
    for s in spec.series:
        while len(s["values"]) < len(spec.categories):
            s["values"].append(0.0)
    try:
        data = CategoryChartData()
        data.categories = spec.categories
        for s in spec.series:
            data.add_series(str(s.get("name") or "Serie"), [float(v) for v in s["values"]])
        if spec.chart_type == "line":
            xl_type = XL_CHART_TYPE.LINE_MARKERS
        elif spec.chart_type == "pie":
            xl_type = XL_CHART_TYPE.PIE
        elif spec.chart_type == "doughnut":
            xl_type = XL_CHART_TYPE.DOUGHNUT
        elif spec.stacked:
            xl_type = XL_CHART_TYPE.COLUMN_STACKED
        else:
            xl_type = XL_CHART_TYPE.COLUMN_CLUSTERED
        graphic = slide.shapes.add_chart(xl_type, Inches(x), Inches(y), Inches(w), Inches(h), data)
        chart = graphic.chart
        chart.has_title = False
        chart.font.size = Pt(10)
        chart.font.name = palette.body_font
        chart.font.color.rgb = _rgb(palette.muted)
        colors = list(palette.chart_colors) or ["#1D4ED8", "#0EA5E9", "#F59E0B"]
        plot = chart.plots[0]
        is_pie = spec.chart_type in ("pie", "doughnut")
        if is_pie:
            plot.vary_by_categories = True
            try:
                plot.has_data_labels = True
                labels = plot.data_labels
                labels.show_percentage = True
                labels.show_value = False
                labels.show_category_name = False
                labels.font.size = Pt(10)
                labels.font.bold = True
                labels.font.color.rgb = _rgb("#FFFFFF")
            except Exception:
                pass
            try:
                series0 = plot.series[0]
                for idx, point in enumerate(series0.points):
                    fill = point.format.fill
                    fill.solid()
                    fill.fore_color.rgb = _rgb(colors[idx % len(colors)])
                    point.format.line.color.rgb = _rgb(palette.bg)
            except Exception:
                pass
        else:
            if hasattr(plot, "gap_width") and spec.chart_type == "bar":
                plot.gap_width = 70
            if hasattr(plot, "overlap") and spec.stacked and spec.chart_type == "bar":
                plot.overlap = 100
            for i, series in enumerate(plot.series):
                color = colors[i % len(colors)]
                try:
                    if spec.chart_type == "line":
                        series.format.line.color.rgb = _rgb(color)
                        series.format.line.width = Pt(2.5)
                        series.smooth = False
                        series.marker_size = 6
                        series.marker.format.fill.solid()
                        series.marker.format.fill.fore_color.rgb = _rgb(color)
                        series.marker.format.line.color.rgb = _rgb(color)
                    else:
                        series.format.fill.solid()
                        series.format.fill.fore_color.rgb = _rgb(color)
                        series.format.line.fill.background()
                except Exception:
                    pass
            try:
                grid = _grid_color(palette)
                va = chart.value_axis
                va.has_major_gridlines = True
                va.major_gridlines.format.line.color.rgb = _rgb(grid)
                va.major_gridlines.format.line.width = Pt(0.75)
                va.tick_labels.font.size = Pt(9.5)
                va.tick_labels.font.color.rgb = _rgb(palette.muted)
                va.format.line.fill.background()
                va.has_title = False
                ca = chart.category_axis
                ca.tick_labels.font.size = Pt(9.5)
                ca.tick_labels.font.color.rgb = _rgb(palette.muted)
                ca.format.line.color.rgb = _rgb(palette.border)
                ca.has_title = False
            except Exception:
                pass
        show_legend = is_pie or len(spec.series) > 1
        chart.has_legend = show_legend
        if show_legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            chart.legend.font.size = Pt(10)
            chart.legend.font.color.rgb = _rgb(palette.muted)
        return True
    except Exception:
        return False


def _slide_quote(prs, doc: DocumentModel, section: Section, palette: Palette, use_template_bg: bool, page: int, total: int) -> Any:
    slide = prs.slides.add_slide(_pick_layout(prs))
    if not use_template_bg:
        _apply_background(slide, palette.surface_alt if not palette.is_dark else palette.surface)
    _rect(slide, 0, 0, 0.22, SLIDE_H, palette.accent)
    _add_text(slide, 1.15, 1.25, 2.0, 1.2, "“", 110, palette.accent, palette.title_font, bold=True)
    quote = section.title or section.body
    size = 32 if len(quote) <= 120 else 26
    _add_text(slide, 1.5, 2.45, SLIDE_W - 3.0, 2.2, quote, size, palette.text, palette.title_font, bold=True, italic=True, line_spacing=1.08)
    author = section.subtitle or section.body if section.title else section.subtitle
    if author:
        _add_text(slide, 1.5, 4.95, SLIDE_W - 3.0, 0.45, f"— {author}" if not author.startswith("—") else author, 15, palette.muted, palette.body_font)
    _rect(slide, 1.5, 4.72, 1.1, 0.065, palette.primary)
    _add_footer(slide, doc, palette, page, total)
    return slide


def _slide_closing(prs, doc: DocumentModel, section: Section, palette: Palette, use_template_bg: bool, page: int, total: int) -> Any:
    slide = prs.slides.add_slide(_pick_layout(prs))
    if not use_template_bg:
        _apply_background(slide, palette.bg)
    _rect(slide, 0, 0, 0.22, SLIDE_H, palette.primary)
    _rect(slide, ML, 0.72, 0.85, 0.065, palette.accent)
    _add_text(slide, ML, 0.92, CONTENT_W, 0.9, section.title, _title_size(section.title, base=38), palette.text, palette.title_font, bold=True, line_spacing=1.0)
    y = 1.9
    if section.subtitle:
        _add_text(slide, ML, y, CONTENT_W, 0.45, section.subtitle, 16, palette.muted, palette.body_font)
        y += 0.58
    bullets = section.bullets[:3]
    if bullets:
        n = len(bullets)
        gap = 0.28
        card_w = (CONTENT_W - gap * (n - 1)) / n
        card_h = 2.15
        for i, bullet in enumerate(bullets):
            cx = ML + i * (card_w + gap)
            _rect(slide, cx, y + 0.1, card_w, card_h, palette.surface, line=palette.border, rounded=True)
            circle = _oval(slide, cx + 0.25, y + 0.34, 0.5, 0.5, palette.primary if i % 2 == 0 else palette.accent)
            tf = circle.text_frame
            tf.margin_left = 0
            tf.margin_right = 0
            tf.margin_top = 0
            tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            run = p.add_run()
            _set_run(run, str(i + 1), 15, palette.on_primary, palette.body_font, bold=True)
            _add_text(slide, cx + 0.25, y + 1.02, card_w - 0.5, 1.05, bullet, 16, palette.text, palette.body_font, bold=True, line_spacing=1.06)
        y += card_h + 0.35
    if section.callout:
        _add_text(slide, ML, max(y, 5.65), CONTENT_W, 0.6, section.callout, 17, palette.accent if not palette.is_dark else palette.accent, palette.body_font, bold=True, line_spacing=1.05)
        y += 0.65
    if section.body.strip():
        _body_block(slide, section.body, palette, ML, min(max(y, 5.55), 6.1), CONTENT_W, 6.85 - min(max(y, 5.55), 6.1), base_size=13.5, muted=True)
    _add_footer(slide, doc, palette, page, total)
    return slide


def _dispatch_slide(prs, doc: DocumentModel, section: Section, palette: Palette, use_template_bg: bool, page: int, total: int) -> Any:
    kind = section.kind
    layout = section.layout
    has_image = bool(section.image and os.path.exists(section.image))

    if kind == "cover":
        return _slide_cover(prs, doc, palette, use_template_bg, section.title or doc.title, section.subtitle or doc.subtitle)
    if kind == "closing":
        return _slide_closing(prs, doc, section, palette, use_template_bg, page, total)
    if kind == "quote" or layout == "quote":
        return _slide_quote(prs, doc, section, palette, use_template_bg, page, total)

    if layout == "image_full" and has_image:
        slide = _slide_image_full(prs, doc, section, palette, use_template_bg, page, total)
    elif (layout == "image_right" or (layout == "auto" and has_image and not section.table and not section.chart and not section.metrics)) and has_image:
        slide = _slide_image_right(prs, doc, section, palette, use_template_bg, page, total)
    elif kind == "metrics" or layout == "metrics" or (layout == "auto" and section.metrics and not section.table and not section.chart):
        slide = _slide_metrics(prs, doc, section, palette, use_template_bg, page, total)
    elif kind == "table" or layout == "table" or (layout == "auto" and section.table and section.table.headers and not section.chart):
        slide = _slide_table(prs, doc, section, palette, use_template_bg, page, total)
    elif kind == "chart" or layout == "chart" or (layout == "auto" and section.chart and section.chart.categories):
        slide = _slide_chart(prs, doc, section, palette, use_template_bg, page, total)
    else:
        slide = _slide_content(prs, doc, section, palette, use_template_bg, page, total)
    _add_notes(slide, section.notes)
    return slide


# ---------------------------------------------------------------------------
# API pública
# ---------------------------------------------------------------------------


def build_pptx(doc: DocumentModel, out_path: str, session_dir: str | Path | None = None) -> str:
    """Genera un .pptx editable y devuelve la ruta del archivo."""
    doc = doc.normalized()
    palette, from_template = resolve_document_palette(doc)
    if from_template:
        palette = palette
    else:
        palette = get_palette(doc.palette)
    prs, use_template = _open_presentation(doc)
    use_template_bg = use_template
    sections = effective_sections(doc)
    total = max(1, len(sections))
    for idx, section in enumerate(sections, start=1):
        _dispatch_slide(prs, doc, section, palette, use_template_bg, idx, total)

    # Propiedades del archivo
    try:
        props = prs.core_properties
        props.title = doc.title
        props.author = doc.author or doc.company or "DocuStudio Pro"
        props.subject = doc.subtitle
        props.comments = "Generado con DocuStudio Pro"
    except Exception:
        pass

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return str(out)
