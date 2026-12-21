"""16:9 slide PDF builder."""

from __future__ import annotations

import os
from pathlib import Path

from reportlab.pdfbase import pdfmetrics
from reportlab.pdfgen import canvas as rl_canvas

from core.charts import render_chart_png
from core.models import DocumentModel, Section, TableData
from core.palettes import Palette
from core.pdf.styles import (
    CW,
    FOOTER_TOP,
    ML,
    MR,
    SLIDE_H,
    SLIDE_W,
    _apply_min_widths,
    _auto_size,
    _c,
    _draw_image_contain,
    _draw_image_cover,
    _draw_lines,
    _fill_rect,
    _fit_lines,
    _fonts,
    _image_size,
    _looks_numeric,
    _oval,
    _round_rect,
    _safe,
    _slide_footer,
    _wrap_lines,
    safe_short,
)
from core.pptx_builder import effective_sections

# Portada y layouts de diapositivas (PDF 16:9)
# ---------------------------------------------------------------------------


def _pdf_slide_cover(canv, doc: DocumentModel, palette: Palette, title: str, subtitle: str) -> None:
    fonts = _fonts(palette)
    _fill_rect(canv, 0, 0, SLIDE_W, SLIDE_H, palette.bg)
    _fill_rect(canv, 688, 0, SLIDE_W - 688, SLIDE_H, palette.surface)
    _oval(canv, 760, 54, 245, 245, palette.surface_alt)
    _oval(canv, 832, 266, 166, 166, palette.primary if not palette.is_dark else palette.surface_alt)
    _fill_rect(canv, 749, 436, 108, 6.5, palette.accent)
    _fill_rect(canv, 749, 412, 68, 6.5, palette.primary)
    _fill_rect(canv, 0, 0, 16, SLIDE_H, palette.primary)
    x = ML
    _fill_rect(canv, x, 124, 68, 5.4, palette.accent)
    title = _safe(title)
    size = _auto_size(title, fonts["title"], 600, 41.0, 27.0, max_lines=3)
    lines = _fit_lines(title, fonts["title"], size, 600, 3)
    bottom = _draw_lines(canv, x, 141, lines, fonts["title"], size, palette.text, leading=1.02)
    y = max(bottom + 20, 300.0)
    if subtitle:
        sub_size = _auto_size(subtitle, fonts["body"], 590, 16.0, 12.5, max_lines=3)
        sub_lines = _fit_lines(subtitle, fonts["body"], sub_size, 590, 3)
        y = _draw_lines(canv, x, y, sub_lines, fonts["body"], sub_size, palette.muted, leading=1.14) + 26
    else:
        y += 10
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
        meta_text = _safe("  ┬À  ".join(meta))
        meta_lines = _fit_lines(meta_text, fonts["body"], 10.5, 590, 2)
        _draw_lines(canv, x, max(min(y, 420.0), 388.0), meta_lines, fonts["body"], 10.5, palette.muted, leading=1.2)


def _pdf_slide_header(canv, section: Section, palette: Palette) -> float:
    fonts = _fonts(palette)
    _fill_rect(canv, ML, 33, 61, 4.7, palette.accent)
    title = _safe(section.title or "Secci├│n")
    size = _auto_size(title, fonts["title"], CW, 27.0, 18.0, max_lines=2)
    lines = _fit_lines(title, fonts["title"], size, CW, 2)
    bottom = _draw_lines(canv, ML, 45, lines, fonts["title"], size, palette.text, leading=1.03)
    y = bottom + 6
    if section.subtitle:
        sub_size = _auto_size(section.subtitle, fonts["body"], CW, 12.5, 10.0, max_lines=2)
        sub_lines = _fit_lines(section.subtitle, fonts["body"], sub_size, CW, 2)
        y = _draw_lines(canv, ML, y, sub_lines, fonts["body"], sub_size, palette.muted, leading=1.1) + 8
    return y + 8


def _pdf_slide_callout(canv, text: str, palette: Palette) -> None:
    if not (text or "").strip():
        return
    x, top, w, h = ML, 436.0, CW, 55.0
    _round_rect(canv, x, top, w, h, palette.surface, radius=8)
    _fill_rect(canv, x, top + 7, 5.4, h - 14, palette.accent)
    fonts = _fonts(palette)
    size = 10.2
    lines = _fit_lines(text, fonts["bold"], size, w - 36, 2)
    total_h = len(lines) * size * 1.1
    _draw_lines(canv, x + 20, top + (h - total_h) / 2 - 1, lines, fonts["bold"], size, palette.text, leading=1.1)
    canv.setFont(fonts["bold"], size)


def _pdf_slide_bullets(canv, bullets: list[str], palette: Palette, x: float, top: float, w: float, bottom: float, base_size: float = 17.0) -> None:
    bullets = bullets[:3]
    if not bullets:
        return
    fonts = _fonts(palette)
    avail = max(30.0, bottom - top)
    count = max(len(bullets), 2)
    row_h = max(30.0, min(74.0, avail / count - 8))
    size = base_size if row_h >= 58 else (15.0 if row_h >= 46 else 13.0)
    cursor = top + 2
    for i, bullet in enumerate(bullets):
        lines = _fit_lines(bullet, fonts["body"], size, w - 26, 3)
        color = palette.primary if i % 2 == 0 else palette.accent
        _fill_rect(canv, x, cursor + size * 0.32, 10, 10, color)
        _draw_lines(canv, x + 25, cursor, lines, fonts["body"], size, palette.text, leading=1.06)
        cursor += row_h + 8


def _pdf_slide_body(canv, text: str, palette: Palette, x: float, top: float, w: float, h: float, base_size: float = 14.0, muted: bool = False) -> None:
    if not (text or "").strip():
        return
    fonts = _fonts(palette)
    paragraphs = [p.strip() for p in (text or "").split("\n") if p.strip()]
    size = base_size
    if len(text) > 600:
        size = max(9.5, base_size - 3)
    elif len(text) > 360:
        size = max(10.0, base_size - 1.5)
    cursor = top
    max_lines_est = max(1, int(h / (size * 1.2)))
    per_par = max(1, max_lines_est // max(1, len(paragraphs)))
    for para in paragraphs:
        lines = _fit_lines(para, fonts["body"], size, w, min(per_par + 1, 8))
        nb = _draw_lines(canv, x, cursor, lines, fonts["body"], size, palette.muted if muted else palette.text, leading=1.18)
        cursor = nb + 5
        if cursor >= top + h - size:
            break


def _pdf_slide_content(canv, doc: DocumentModel, section: Section, palette: Palette, page: int, total: int) -> None:
    _fill_rect(canv, 0, 0, SLIDE_W, SLIDE_H, palette.bg)
    top = _pdf_slide_header(canv, section, palette)
    bottom = 429.0 if section.callout else 493.0
    if section.code.strip():
        code_top = top + 6
        if section.bullets or section.body.strip():
            upper_h = min(135.0, (bottom - top) * 0.42)
            if section.bullets:
                _pdf_slide_bullets(canv, section.bullets, palette, ML, top + 4, CW, top + upper_h, base_size=14.5)
            elif section.body.strip():
                _pdf_slide_body(canv, section.body, palette, ML, top + 4, CW, upper_h, base_size=12.5)
            code_top = top + upper_h + 12
        code_h = max(90.0, bottom - code_top)
        _round_rect(canv, ML, code_top, CW, code_h, palette.surface, radius=8, stroke=palette.border, line_width=0.7)
        _fill_rect(canv, ML, code_top + 8, 5, code_h - 16, palette.primary)
        code_lines = section.code.strip().splitlines()[:14]
        _draw_lines(canv, ML + 18, code_top + 14, code_lines, "Courier", 10.0, palette.text, leading=1.22, max_w=CW - 36)
    elif section.bullets:
        body_h = 0.0
        if section.body.strip() and (bottom - top) > 175:
            body_h = min(76.0, (bottom - top) * 0.3)
        _pdf_slide_bullets(canv, section.bullets, palette, ML, top + 4, CW, bottom - (body_h + 8 if body_h else 0), base_size=17.0)
        if body_h:
            _pdf_slide_body(canv, section.body, palette, ML, bottom - body_h + 4, CW, body_h, base_size=10.8, muted=True)
    elif section.body.strip():
        _pdf_slide_body(canv, section.body, palette, ML, top + 8, CW, bottom - top - 8, base_size=15.5)
    _pdf_slide_callout(canv, section.callout, palette)
    _slide_footer(canv, doc, palette, page, total)


def _pdf_slide_metrics(canv, doc: DocumentModel, section: Section, palette: Palette, page: int, total: int) -> None:
    _fill_rect(canv, 0, 0, SLIDE_W, SLIDE_H, palette.bg)
    top = _pdf_slide_header(canv, section, palette)
    fonts = _fonts(palette)
    metrics = section.metrics[:4]
    extra = bool(section.bullets or section.body.strip())
    cards_bottom = 340.0 if extra else (429.0 if section.callout else 493.0)
    cards_top = top + 8
    card_h = max(130.0, min(230.0, cards_bottom - cards_top))
    n = max(1, len(metrics))
    gap = 20.0
    card_w = (CW - gap * (n - 1)) / n
    for i, metric in enumerate(metrics):
        cx = ML + i * (card_w + gap)
        _round_rect(canv, cx, cards_top, card_w, card_h, palette.surface, radius=9, stroke=palette.border, line_width=0.7)
        _fill_rect(canv, cx + 16, cards_top + 17, 40, 5, palette.accent if i % 2 else palette.primary)
        value = _safe(str(metric.get("value", "")))
        value_size = 31.0 if len(value) <= 7 else (25.0 if len(value) <= 11 else 20.0)
        value_x = cx + 16
        value_w = card_w - 32
        vy = cards_top + card_h * 0.27
        _draw_lines(canv, value_x, vy, _fit_lines(value, fonts["title"], value_size, value_w, 2), fonts["title"], value_size, palette.primary, leading=1.0)
        label_size = 10.2
        ly = cards_top + card_h * 0.67
        _draw_lines(canv, value_x, ly, _fit_lines(str(metric.get("label", "")), fonts["body"], label_size, value_w, 3), fonts["body"], label_size, palette.muted, leading=1.1)
    y = cards_bottom + 16
    if section.bullets:
        _pdf_slide_bullets(canv, section.bullets, palette, ML, y, CW, 429.0 if section.callout else 493.0, base_size=14.5)
    elif section.body.strip():
        _pdf_slide_body(canv, section.body, palette, ML, y, CW, (429.0 if section.callout else 493.0) - y, base_size=10.8, muted=True)
    _pdf_slide_callout(canv, section.callout, palette)
    _slide_footer(canv, doc, palette, page, total)


def _pdf_slide_image_right(canv, doc: DocumentModel, section: Section, palette: Palette, page: int, total: int, session: Path, index: int) -> None:
    _fill_rect(canv, 0, 0, SLIDE_W, SLIDE_H, palette.bg)
    top = _pdf_slide_header(canv, section, palette)
    fonts = _fonts(palette)
    img_x = 529.0
    img_w = SLIDE_W - MR - img_x
    img_top = 117.0
    caption_h = 24.0 if section.image_caption else 0.0
    img_h = 493.0 - caption_h - img_top
    _round_rect(canv, img_x - 3, img_top - 3, img_w + 6, img_h + 6, palette.surface, radius=9, stroke=palette.border, line_width=0.6)
    ok = False
    if section.image and os.path.exists(section.image):
        ok = _draw_image_contain(canv, section.image, img_x + 7, img_top + 7, img_w - 14, img_h - 14)
    if not ok:
        _fill_rect(canv, img_x + 10, img_top + 10, img_w - 20, img_h - 20, palette.surface_alt)
        msg = _fit_lines("Espacio reservado para imagen", fonts["body"], 10.0, img_w - 40, 2)
        _draw_lines(canv, img_x + 20, img_top + img_h / 2 - 12, msg, fonts["body"], 10.0, palette.muted, align="center", max_w=img_w - 40)
    if section.image_caption:
        _draw_lines(canv, img_x, img_top + img_h + 5, _fit_lines(section.image_caption, fonts["body"], 8.4, img_w, 1), fonts["body"], 8.4, palette.muted)
    left_w = img_x - ML - 32
    col_bottom = 493.0
    content_bottom = col_bottom
    if section.callout:
        box_top = col_bottom - 62.0
        _round_rect(canv, ML, box_top, left_w, 59.0, palette.surface, radius=8)
        _fill_rect(canv, ML, box_top + 7, 5, 45, palette.accent)
        size = 9.8
        lines = _fit_lines(section.callout, fonts["bold"], size, left_w - 30, 2)
        lh = len(lines) * size * 1.1
        _draw_lines(canv, ML + 18, box_top + (59 - lh) / 2 - 1, lines, fonts["bold"], size, palette.text, leading=1.1)
        content_bottom = box_top - 8
    if section.bullets:
        _pdf_slide_bullets(canv, section.bullets, palette, ML, top + 4, left_w, content_bottom, base_size=15.2)
    elif section.body.strip():
        _pdf_slide_body(canv, section.body, palette, ML, top + 4, left_w, content_bottom - top - 4, base_size=13.0)
    _slide_footer(canv, doc, palette, page, total)


def _pdf_slide_image_full(canv, doc: DocumentModel, section: Section, palette: Palette, page: int, total: int, session: Path, index: int) -> None:
    _fill_rect(canv, 0, 0, SLIDE_W, SLIDE_H, palette.bg)
    fonts = _fonts(palette)
    panel_w = 414.0
    ok = False
    if section.image and os.path.exists(section.image):
        ok = _draw_image_cover(canv, section.image, panel_w, 0, SLIDE_W - panel_w, SLIDE_H, session, f"full_{index}")
    if not ok:
        _fill_rect(canv, panel_w, 0, SLIDE_W - panel_w, SLIDE_H, palette.surface_alt)
        msg = _fit_lines("Espacio reservado para imagen", fonts["body"], 10.0, SLIDE_W - panel_w - 60, 2)
        _draw_lines(canv, panel_w + 30, SLIDE_H / 2 - 12, msg, fonts["body"], 10.0, palette.muted, align="center", max_w=SLIDE_W - panel_w - 60)
    _fill_rect(canv, 0, 0, panel_w, SLIDE_H, palette.surface)
    _fill_rect(canv, 0, 0, 10, SLIDE_H, palette.primary)
    tx = 45.0
    tw = panel_w - tx - 32.0
    _fill_rect(canv, tx, 52, 58, 4.7, palette.accent)
    title = _safe(section.title or "Secci├│n")
    size = _auto_size(title, fonts["title"], tw, 24.0, 16.5, max_lines=4)
    lines = _fit_lines(title, fonts["title"], size, tw, 4)
    bottom = _draw_lines(canv, tx, 66, lines, fonts["title"], size, palette.text, leading=1.03)
    y = bottom + 8
    if section.subtitle:
        sub_size = _auto_size(section.subtitle, fonts["body"], tw, 10.8, 9.0, max_lines=2)
        y = _draw_lines(canv, tx, y, _fit_lines(section.subtitle, fonts["body"], sub_size, tw, 2), fonts["body"], sub_size, palette.muted, leading=1.1) + 10
    y += 6
    callout_top = None
    bottom_limit = 493.0
    if section.callout:
        callout_top = 493.0 - 76.0
        bg = palette.surface_alt if palette.is_dark else palette.bg
        _round_rect(canv, tx, callout_top, tw, 68.0, bg, radius=8)
        _fill_rect(canv, tx, callout_top + 8, 5, 52, palette.accent)
        size = 9.6
        lines = _fit_lines(section.callout, fonts["bold"], size, tw - 28, 3)
        lh = len(lines) * size * 1.1
        _draw_lines(canv, tx + 17, callout_top + (68 - lh) / 2 - 1, lines, fonts["bold"], size, palette.text, leading=1.1)
        bottom_limit = callout_top - 8
    if section.bullets:
        _pdf_slide_bullets(canv, section.bullets, palette, tx, y, tw, bottom_limit, base_size=15.0)
    elif section.body.strip():
        _pdf_slide_body(canv, section.body, palette, tx, y, tw, bottom_limit - y, base_size=11.5)
    if section.image_caption:
        _draw_lines(canv, panel_w + 14, SLIDE_H - 28, _fit_lines(section.image_caption, fonts["body"], 7.8, SLIDE_W - panel_w - 28, 1), fonts["body"], 7.8, "#FFFFFF", align="right", max_w=SLIDE_W - panel_w - 28)
    _slide_footer(canv, doc, palette, page, total, x=tx, w=panel_w - tx - 22)


def _pdf_draw_table(canv, table: TableData, palette: Palette, x: float, top: float, w: float, max_h: float) -> float:
    """Dibuja una tabla en canvas. Devuelve la altura usada."""
    fonts = _fonts(palette)
    headers = list(table.headers)
    rows = [list(r) for r in table.rows]
    ncols = len(headers)
    if ncols == 0:
        return 0.0
    weights: list[float] = []
    for c in range(ncols):
        lengths = [len(str(headers[c]))] + [len(str(r[c])) if c < len(r) else 0 for r in rows[:12]]
        weights.append(max(4.0, min(32.0, float(max(lengths)))) + 2.0)
    total_w = sum(weights) or 1.0
    widths = _apply_min_widths([w * wt / total_w for wt in weights], w, 54.0)
    nrows_total = len(rows) + 1
    if nrows_total <= 5:
        body_size, pad, row_min = 9.4, 6.0, 27.0
    elif nrows_total <= 8:
        body_size, pad, row_min = 8.6, 5.0, 22.0
    else:
        body_size, pad, row_min = 7.8, 4.0, 18.0
    head_size = 9.4

    # Cabecera
    head_lines = [_fit_lines(str(h), fonts["bold"], head_size, widths[c] - 10, 2) for c, h in enumerate(headers)]
    head_h = max(28.0, max(len(ls) for ls in head_lines) * head_size * 1.1 + 12)
    used = head_h
    # Filas que caben
    row_layout: list[tuple[list[list[str]], float]] = []
    for row in rows:
        cell_lines = [
            _fit_lines(str(row[c]) if c < len(row) else "", fonts["body"], body_size, widths[c] - 10, 3)
            for c in range(ncols)
        ]
        lines_max = max(1, max(len(ls) for ls in cell_lines))
        rh = max(row_min, lines_max * body_size * 1.12 + 2 * pad)
        if used + rh > max_h and row_layout:
            break
        row_layout.append((cell_lines, rh))
        used += rh
    truncated = len(row_layout) < len(rows)

    # Cabecera
    _fill_rect(canv, x, top, w, head_h, palette.primary)
    cx = x
    for c in range(ncols):
        lines = head_lines[c]
        lh = len(lines) * head_size * 1.1
        _draw_lines(canv, cx + 5, top + (head_h - lh) / 2, lines, fonts["bold"], head_size, palette.on_primary, leading=1.1)
        cx += widths[c]
    cursor = top + head_h
    for r_idx, (cell_lines, rh) in enumerate(row_layout):
        fill = palette.bg if r_idx % 2 == 0 else palette.surface
        if (palette.surface or "").lower() == (palette.bg or "").lower():
            fill = palette.surface if r_idx % 2 == 0 else palette.surface_alt
        _fill_rect(canv, x, cursor, w, rh, fill)
        cx = x
        for c in range(ncols):
            lines = cell_lines[c]
            lh = len(lines) * body_size * 1.12
            value = rows[r_idx][c] if c < len(rows[r_idx]) else ""
            is_num = _looks_numeric(value)
            ty = cursor + (rh - lh) / 2
            if is_num:
                for ln in lines:
                    lw = pdfmetrics.stringWidth(ln, fonts["body"], body_size)
                    canv.setFont(fonts["body"], body_size)
                    canv.setFillColor(_c(palette.text))
                    canv.drawString(cx + widths[c] - 5 - lw, SLIDE_H - (ty + body_size * 0.86), ln)
                    ty += body_size * 1.12
            else:
                _draw_lines(canv, cx + 5, ty, lines, fonts["body"], body_size, palette.text, leading=1.12)
            cx += widths[c]
        # L├¡nea inferior fina
        canv.setStrokeColor(_c(palette.border))
        canv.setLineWidth(0.4)
        canv.line(x, SLIDE_H - cursor - rh, x + w, SLIDE_H - cursor - rh)
        cursor += rh
    if truncated:
        canv.setFont(fonts["italic"], 8.0)
        canv.setFillColor(_c(palette.muted))
        canv.drawString(x, SLIDE_H - cursor - 12, _safe(f"ÔÇª {len(rows) - len(row_layout)} filas m├ís (ver Excel)"))
        cursor += 16
    return cursor - top


def _pdf_slide_table(canv, doc: DocumentModel, section: Section, palette: Palette, page: int, total: int) -> None:
    _fill_rect(canv, 0, 0, SLIDE_W, SLIDE_H, palette.bg)
    top = _pdf_slide_header(canv, section, palette)
    fonts = _fonts(palette)
    y = top + 2
    bottom = 429.0 if section.callout else 493.0
    if section.body.strip():
        body_h = 48.0 if len(section.body) < 230 else 64.0
        _pdf_slide_body(canv, section.body, palette, ML, y, CW, body_h, base_size=10.2, muted=True)
        y += body_h + 4
    used = 0.0
    if section.table and section.table.headers:
        used = _pdf_draw_table(canv, section.table, palette, ML, y, CW, bottom - y)
        if section.table.caption:
            canv.setFont(fonts["italic"], 7.8)
            canv.setFillColor(_c(palette.muted))
            canv.drawString(ML, SLIDE_H - (y + used + 10), safe_short(section.table.caption, 140))
    elif section.bullets:
        _pdf_slide_bullets(canv, section.bullets, palette, ML, y, CW, bottom, base_size=15.5)
    _pdf_slide_callout(canv, section.callout, palette)
    _slide_footer(canv, doc, palette, page, total)


def _pdf_slide_chart(canv, doc: DocumentModel, section: Section, palette: Palette, page: int, total: int, session: Path, index: int) -> None:
    _fill_rect(canv, 0, 0, SLIDE_W, SLIDE_H, palette.bg)
    top = _pdf_slide_header(canv, section, palette)
    bottom = 429.0 if section.callout else 493.0
    box_top = top + 2
    box_h = bottom - box_top
    ok = False
    if section.chart is not None and section.chart.categories and section.chart.series:
        out = session / "charts" / f"pdf_slide_{index}.png"
        rendered = render_chart_png(section.chart, palette, out, width=9.4, height=5.0, dpi=170)
        if rendered and os.path.exists(rendered):
            # Imagen dentro del ├írea, centrada
            size = _image_size(rendered)
            if size:
                iw, ih = size
                src = iw / ih
                box = CW / box_h
                if src > box:
                    pw, ph = CW, CW / src
                else:
                    ph, pw = box_h, box_h * src
                px = ML + (CW - pw) / 2
                py = box_top + (box_h - ph) / 2
                try:
                    canv.drawImage(rendered, px, SLIDE_H - py - ph, width=pw, height=ph)
                    ok = True
                except Exception:
                    ok = False
    if not ok:
        fonts = _fonts(palette)
        _round_rect(canv, ML, box_top, CW, box_h, palette.surface, radius=10, stroke=palette.border, line_width=0.7)
        msg = _fit_lines("Sin datos para el gr├ífico", fonts["body"], 13.0, CW - 60, 2)
        _draw_lines(canv, ML + 30, box_top + box_h / 2 - 12, msg, fonts["body"], 13.0, palette.muted, align="center", max_w=CW - 60)
    _pdf_slide_callout(canv, section.callout, palette)
    _slide_footer(canv, doc, palette, page, total)


def _pdf_slide_quote(canv, doc: DocumentModel, section: Section, palette: Palette, page: int, total: int) -> None:
    _fill_rect(canv, 0, 0, SLIDE_W, SLIDE_H, palette.surface if palette.is_dark else palette.surface_alt)
    _fill_rect(canv, 0, 0, 16, SLIDE_H, palette.accent)
    fonts = _fonts(palette)
    canv.setFont(fonts["title"], 88)
    canv.setFillColor(_c(palette.accent))
    canv.drawString(80, SLIDE_H - 150, "ÔÇ£")
    quote = _safe(section.title or section.body)
    size = _auto_size(quote, fonts["title"], SLIDE_W - 220, 28.0, 18.0, max_lines=4)
    lines = _fit_lines(quote, fonts["title"], size, SLIDE_W - 220, 4)
    bottom = _draw_lines(canv, 108, 196, lines, fonts["title"], size, palette.text, leading=1.08)
    author = section.subtitle or (section.body if section.title else "")
    rule_y = max(bottom + 16, 338.0)
    _fill_rect(canv, 108, rule_y, 80, 4.7, palette.primary)
    if author:
        author_text = _safe(author)
        if not author_text.startswith("ÔÇö"):
            author_text = "ÔÇö " + author_text
        _draw_lines(canv, 108, rule_y + 16, _fit_lines(author_text, fonts["body"], 13.0, SLIDE_W - 220, 2), fonts["body"], 13.0, palette.muted, leading=1.12)
    _slide_footer(canv, doc, palette, page, total)


def _pdf_slide_closing(canv, doc: DocumentModel, section: Section, palette: Palette, page: int, total: int) -> None:
    _fill_rect(canv, 0, 0, SLIDE_W, SLIDE_H, palette.bg)
    _fill_rect(canv, 0, 0, 16, SLIDE_H, palette.primary)
    fonts = _fonts(palette)
    _fill_rect(canv, ML, 52, 61, 4.7, palette.accent)
    title = _safe(section.title or "Siguientes pasos")
    size = _auto_size(title, fonts["title"], CW, 31.0, 21.0, max_lines=2)
    bottom = _draw_lines(canv, ML, 66, _fit_lines(title, fonts["title"], size, CW, 2), fonts["title"], size, palette.text, leading=1.0)
    y = bottom + 10
    if section.subtitle:
        sub_size = _auto_size(section.subtitle, fonts["body"], CW, 13.5, 10.5, max_lines=2)
        y = _draw_lines(canv, ML, y, _fit_lines(section.subtitle, fonts["body"], sub_size, CW, 2), fonts["body"], sub_size, palette.muted, leading=1.1) + 10
    bullets = section.bullets[:3]
    if bullets:
        y += 6
        n = len(bullets)
        gap = 20.0
        card_w = (CW - gap * (n - 1)) / n
        card_h = 148.0
        for i, bullet in enumerate(bullets):
            cx = ML + i * (card_w + gap)
            _round_rect(canv, cx, y, card_w, card_h, palette.surface, radius=9, stroke=palette.border, line_width=0.7)
            circle_color = palette.primary if i % 2 == 0 else palette.accent
            _oval(canv, cx + 18, y + 20, 34, 34, circle_color)
            canv.setFont(fonts["bold"], 13)
            canv.setFillColor(_c(palette.on_primary))
            num = str(i + 1)
            nw = pdfmetrics.stringWidth(num, fonts["bold"], 13)
            canv.drawString(cx + 18 + (34 - nw) / 2, SLIDE_H - (y + 20 + 22), num)
            b_size = 13.0 if len(bullet) <= 48 else 11.5
            lines = _fit_lines(bullet, fonts["bold"], b_size, card_w - 36, 3)
            _draw_lines(canv, cx + 18, y + 68, lines, fonts["bold"], b_size, palette.text, leading=1.08)
        y += card_h + 22
    if section.callout:
        c_size = 13.5
        c_lines = _fit_lines(section.callout, fonts["bold"], c_size, CW, 2)
        c_top = max(y, 398.0)
        _draw_lines(canv, ML, c_top, c_lines, fonts["bold"], c_size, palette.accent, leading=1.08)
        y = c_top + len(c_lines) * c_size * 1.08 + 8
    if section.body.strip():
        body_top = min(max(y, 398.0), 428.0)
        _pdf_slide_body(canv, section.body, palette, ML, body_top, CW, 493.0 - body_top, base_size=11.0, muted=True)
    _slide_footer(canv, doc, palette, page, total)


def _export_slides_pdf(doc: DocumentModel, out_path: str, palette: Palette, session: Path) -> str:
    sections = effective_sections(doc)
    total = max(1, len(sections))
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    canv = rl_canvas.Canvas(str(out), pagesize=(SLIDE_W, SLIDE_H))
    try:
        canv.setTitle(_safe(doc.title)[:120] or "Documento")
        canv.setAuthor(_safe(doc.author or doc.company or "DocuStudio Pro")[:120])
        canv.setSubject(_safe(doc.subtitle)[:200])
        canv.setCreator("DocuStudio Pro")
    except Exception:
        pass
    for idx, section in enumerate(sections, start=1):
        kind = section.kind
        layout = section.layout
        has_image = bool(section.image and os.path.exists(section.image))
        if kind == "cover":
            _pdf_slide_cover(canv, doc, palette, section.title or doc.title, section.subtitle or doc.subtitle)
        elif kind == "closing":
            _pdf_slide_closing(canv, doc, section, palette, idx, total)
        elif kind == "quote" or layout == "quote":
            _pdf_slide_quote(canv, doc, section, palette, idx, total)
        elif layout == "image_full" and has_image:
            _pdf_slide_image_full(canv, doc, section, palette, idx, total, session, idx)
        elif (layout == "image_right" or (layout == "auto" and has_image and not section.table and not section.chart and not section.metrics)) and has_image:
            _pdf_slide_image_right(canv, doc, section, palette, idx, total, session, idx)
        elif kind == "metrics" or layout == "metrics" or (layout == "auto" and section.metrics and not section.table and not section.chart):
            _pdf_slide_metrics(canv, doc, section, palette, idx, total)
        elif kind == "table" or layout == "table" or (layout == "auto" and section.table and section.table.headers and not section.chart):
            _pdf_slide_table(canv, doc, section, palette, idx, total)
        elif kind == "chart" or layout == "chart" or (layout == "auto" and section.chart and section.chart.categories):
            _pdf_slide_chart(canv, doc, section, palette, idx, total, session, idx)
        else:
            _pdf_slide_content(canv, doc, section, palette, idx, total)
        canv.showPage()
    canv.save()
    return str(out)


# ---------------------------------------------------------------------------
# Informe A4 (platypus)
# ---------------------------------------------------------------------------


