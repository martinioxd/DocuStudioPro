"""Exportador a PDF sin necesidad de Office (reportlab).

Dos modos:
- `report`: documento A4 con portada a color, índice, secciones, tablas,
  llamadas, imágenes y gráficos (papel blanco con variante de impresión).
- `slides`: réplica en PDF 16:9 de las diapositivas (portada, bullets, imagen,
  métricas, tabla, gráfico, cita y cierre).

Todo el texto se adapta a WinAnsi/cp1252 (fuentes integradas de reportlab):
`_safe()` sustituye símbolos no imprimibles (flechas, emojis, etc.).
"""

from __future__ import annotations

import os
import re
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

from PIL import Image as PILImage
from PIL import ImageOps
from reportlab.lib.colors import HexColor
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.platypus import (
    BaseDocTemplate,
    Flowable,
    Frame,
    HRFlowable,
    Image as RLImage,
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
from core.palettes import Palette, get_palette, normalize_hex, print_palette, resolve_document_palette
from core.pptx_builder import effective_sections

# ---------------------------------------------------------------------------
# Saneamiento de texto para fuentes integradas (WinAnsi / cp1252)
# ---------------------------------------------------------------------------

_REPLACEMENTS: dict[str, str] = {
    "→": "->",
    "←": "<-",
    "↔": "<->",
    "⇒": "=>",
    "⇐": "<=",
    "✓": "OK",
    "✔": "OK",
    "✗": "x",
    "✘": "x",
    "★": "*",
    "☆": "*",
    "▶": ">",
    "►": ">",
    "●": "•",
    "▪": "•",
    "◦": "•",
    "\u00a0": " ",
    "\u200b": "",
    "\u200c": "",
    "\u200d": "",
    "\ufeff": "",
    "\u202f": " ",
    "\u2009": " ",
    "\u2007": " ",
    "≥": ">=",
    "≤": "<=",
    "≈": "≈",
    "≠": "!=",
    "∞": "infinito",
    "™": "TM",
    "№": "Nº",
    "½": "1/2",
    "¼": "1/4",
    "¾": "3/4",
    "🟢": "",
    "🔴": "",
    "✅": "OK",
    "❌": "x",
    "⚡": "",
    "🔥": "",
    "💡": "",
    "📈": "",
    "📉": "",
    "📊": "",
    "🚀": "",
    "🎯": "",
    "💼": "",
    "📌": "",
    "👉": "->",
}


def _safe(text: Any) -> str:
    """Convierte a texto imprimible en cp1252 (fuentes estándar de PDF)."""
    if text is None:
        return ""
    s = str(text).replace("\r\n", "\n").replace("\r", "\n").replace("\t", "    ")
    for src, dst in _REPLACEMENTS.items():
        if src in s:
            s = s.replace(src, dst)
    out: list[str] = []
    for ch in s:
        if ch == "\n":
            out.append(ch)
            continue
        try:
            ch.encode("cp1252")
            out.append(ch)
        except UnicodeEncodeError:
            out.append("")
    s = "".join(out)
    # Limpiar espacios dobles sin tocar saltos de línea
    s = re.sub(r"[ \t]{2,}", " ", s)
    return s.strip()


def _c(color: str) -> HexColor:
    return HexColor(normalize_hex(color))


def _apply_min_widths(widths: list[float], total: float, min_w: float) -> list[float]:
    """Reparte el ancho proporcionalmente pero garantizando un mínimo por columna."""
    n = len(widths)
    if n == 0:
        return widths
    min_w = min(min_w, total / n)
    widths = list(widths)
    for _ in range(6):
        deficits = [max(0.0, min_w - w) for w in widths]
        total_deficit = sum(deficits)
        if total_deficit < 0.5:
            break
        free = [i for i, w in enumerate(widths) if w > min_w + 0.01]
        pool = sum(widths[i] - min_w for i in free)
        if pool <= 0.5:
            break
        for i in free:
            widths[i] -= total_deficit * (widths[i] - min_w) / pool
        widths = [max(min_w, w) for w in widths]
    # Ajuste final al total exacto
    scale = total / (sum(widths) or 1.0)
    if abs(scale - 1.0) > 0.002:
        widths = [w * scale for w in widths]
    return widths


def _looks_numeric(value: Any) -> bool:
    raw = str(value or "").strip().replace("€", "").replace("$", "").replace("%", "").replace(" ", "")
    if not raw:
        return False
    raw = raw.replace(".", "").replace(",", ".")
    try:
        float(raw)
        return True
    except ValueError:
        return False


def _fonts(palette: Palette) -> dict[str, str]:
    name = (palette.title_font or "").lower()
    serif = any(key in name for key in ("georgia", "times", "garamond", "cambria", "book", "palatino", "serif"))
    t = "Times" if serif else "Helvetica"
    return {
        "title": t + "-Bold",
        "title_regular": t,
        "title_italic": "Times-Italic" if serif else "Helvetica-Oblique",
        "body": "Helvetica",
        "bold": "Helvetica-Bold",
        "italic": "Helvetica-Oblique",
        "bolditalic": "Helvetica-BoldOblique",
    }


def _markup(text: Any) -> str:
    """Escapa XML y convierte **negrita** y saltos de línea a marcado de Paragraph."""
    s = _safe(text)
    s = escape(s)
    parts = s.split("**")
    s = "".join((p if i % 2 == 0 else f"<b>{p}</b>") for i, p in enumerate(parts))
    return s.replace("\n", "<br/>")


# ---------------------------------------------------------------------------
# Imágenes: recorte para rellenar (slides)
# ---------------------------------------------------------------------------


def _image_size(path: str) -> tuple[int, int] | None:
    try:
        with PILImage.open(path) as img:
            return img.size
    except Exception:
        return None


def _cover_crop(src: str, target_w_pt: float, target_h_pt: float, dest_dir: Path, tag: str) -> str | None:
    """Recorta una imagen al ratio del destino (relleno tipo «cover») y la guarda como JPEG."""
    try:
        with PILImage.open(src) as img:
            img = ImageOps.exif_transpose(img).convert("RGB")
            iw, ih = img.size
            if iw < 1 or ih < 1:
                return None
            target = target_w_pt / target_h_pt
            src_ratio = iw / ih
            if src_ratio > target:
                new_w = int(round(ih * target))
                left = (iw - new_w) // 2
                img = img.crop((left, 0, left + new_w, ih))
            else:
                new_h = int(round(iw / target))
                top = (ih - new_h) // 2
                img = img.crop((0, top, iw, top + new_h))
            max_px = 1800
            if max(img.size) > max_px:
                img.thumbnail((max_px, max_px), PILImage.LANCZOS)
            dest = dest_dir / f"crop_{tag}.jpg"
            dest.parent.mkdir(parents=True, exist_ok=True)
            img.save(dest, format="JPEG", quality=88, optimize=True)
            return str(dest)
    except Exception:
        return None


# ---------------------------------------------------------------------------
# Utilidades de layout para diapositivas (canvas)
# ---------------------------------------------------------------------------

SLIDE_W = 960.0
SLIDE_H = 540.0
ML = 47.0
MR = 47.0
CW = SLIDE_W - ML - MR
FOOTER_TOP = 506.5


def _wrap_lines(text: str, font: str, size: float, max_w: float) -> list[str]:
    """Parte texto en líneas que caben en `max_w` puntos."""
    text = _safe(text)
    if not text:
        return []
    result: list[str] = []
    for raw_line in text.split("\n"):
        words = raw_line.split()
        if not words:
            result.append("")
            continue
        line = ""
        for word in words:
            candidate = f"{line} {word}".strip()
            if pdfmetrics.stringWidth(candidate, font, size) <= max_w or not line:
                if not line and pdfmetrics.stringWidth(word, font, size) > max_w:
                    # Palabra más larga que la caja: partir por caracteres
                    chunk = ""
                    for ch in word:
                        if pdfmetrics.stringWidth(chunk + ch, font, size) <= max_w or not chunk:
                            chunk += ch
                        else:
                            result.append(chunk)
                            chunk = ch
                    line = chunk
                else:
                    line = candidate
            else:
                result.append(line)
                line = word
        if line:
            result.append(line)
    return result


def _draw_lines(
    canv,
    x: float,
    top: float,
    lines: list[str],
    font: str,
    size: float,
    color: str,
    leading: float = 1.12,
    align: str = "left",
    max_w: float = 0.0,
) -> float:
    """Dibuja líneas con `top` como borde superior. Devuelve el borde inferior."""
    canv.setFont(font, size)
    canv.setFillColor(_c(color))
    step = size * leading
    baseline = top + size * 0.86
    for line in lines:
        if align == "center" and max_w:
            w = pdfmetrics.stringWidth(line, font, size)
            canv.drawString(x + (max_w - w) / 2, SLIDE_H - baseline, line)
        elif align == "right" and max_w:
            w = pdfmetrics.stringWidth(line, font, size)
            canv.drawString(x + max_w - w, SLIDE_H - baseline, line)
        else:
            canv.drawString(x, SLIDE_H - baseline, line)
        baseline += step
    return top + len(lines) * step


def _fit_lines(text: str, font: str, size: float, w: float, max_lines: int) -> list[str]:
    lines = _wrap_lines(text, font, size, w)
    if len(lines) > max_lines:
        lines = lines[:max_lines]
        last = lines[-1].rstrip()
        while last and pdfmetrics.stringWidth(last + "…", font, size) > w:
            last = last[:-1]
        lines[-1] = last.rstrip() + "…"
    return lines


def _auto_size(text: str, font: str, w: float, base: float, minimum: float, max_lines: int = 2) -> float:
    size = base
    while size > minimum:
        if len(_wrap_lines(text, font, size, w)) <= max_lines:
            break
        size -= 1.0
    return size


def _fill_rect(canv, x: float, top: float, w: float, h: float, color: str) -> None:
    canv.setFillColor(_c(color))
    canv.rect(x, SLIDE_H - top - h, w, h, fill=1, stroke=0)


def _round_rect(canv, x: float, top: float, w: float, h: float, fill: str | None, radius: float = 8.0, stroke: str | None = None, line_width: float = 0.75) -> None:
    canv.saveState()
    if fill:
        canv.setFillColor(_c(fill))
    if stroke:
        canv.setStrokeColor(_c(stroke))
        canv.setLineWidth(line_width)
    canv.roundRect(x, SLIDE_H - top - h, w, h, radius, fill=1 if fill else 0, stroke=1 if stroke else 0)
    canv.restoreState()


def _oval(canv, x: float, top: float, w: float, h: float, color: str) -> None:
    canv.setFillColor(_c(color))
    canv.ellipse(x, SLIDE_H - top - h, x + w, SLIDE_H - top, fill=1, stroke=0)


def _draw_image_contain(canv, path: str, x: float, top: float, w: float, h: float) -> bool:
    size = _image_size(path)
    if size is None or size[0] < 1 or size[1] < 1:
        return False
    iw, ih = size
    src = iw / ih
    box = w / h
    if src > box:
        pw, ph = w, w / src
    else:
        ph, pw = h, h * src
    px = x + (w - pw) / 2
    py = top + (h - ph) / 2
    try:
        canv.drawImage(path, px, SLIDE_H - py - ph, width=pw, height=ph, mask="auto")
        return True
    except Exception:
        return False


def _draw_image_cover(canv, path: str, x: float, top: float, w: float, h: float, session: Path, tag: str) -> bool:
    cropped = _cover_crop(path, w, h, session, tag)
    if not cropped:
        return False
    try:
        canv.drawImage(cropped, x, SLIDE_H - top - h, width=w, height=h)
        return True
    except Exception:
        return False


def _slide_footer(canv, doc: DocumentModel, palette: Palette, page: int, total: int, x: float = ML, w: float = CW) -> None:
    fonts = _fonts(palette)
    left = doc.title or ""
    if doc.company:
        left = f"{doc.title}  ·  {doc.company}" if doc.title else doc.company
    left = safe_short(left, 86)
    canv.setFont(fonts["body"], 7.6)
    canv.setFillColor(_c(palette.muted))
    canv.drawString(x, SLIDE_H - FOOTER_TOP - 8, left)
    canv.drawRightString(x + w, SLIDE_H - FOOTER_TOP - 8, f"{page:02d} / {total:02d}")


def safe_short(text: str, limit: int) -> str:
    s = _safe(text)
    if len(s) <= limit:
        return s
    return s[: limit - 1].rstrip() + "…"


# ---------------------------------------------------------------------------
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
        meta_text = _safe("  ·  ".join(meta))
        meta_lines = _fit_lines(meta_text, fonts["body"], 10.5, 590, 2)
        _draw_lines(canv, x, max(min(y, 420.0), 388.0), meta_lines, fonts["body"], 10.5, palette.muted, leading=1.2)


def _pdf_slide_header(canv, section: Section, palette: Palette) -> float:
    fonts = _fonts(palette)
    _fill_rect(canv, ML, 33, 61, 4.7, palette.accent)
    title = _safe(section.title or "Sección")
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
    if section.bullets:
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
    title = _safe(section.title or "Sección")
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
        # Línea inferior fina
        canv.setStrokeColor(_c(palette.border))
        canv.setLineWidth(0.4)
        canv.line(x, SLIDE_H - cursor - rh, x + w, SLIDE_H - cursor - rh)
        cursor += rh
    if truncated:
        canv.setFont(fonts["italic"], 8.0)
        canv.setFillColor(_c(palette.muted))
        canv.drawString(x, SLIDE_H - cursor - 12, _safe(f"… {len(rows) - len(row_layout)} filas más (ver Excel)"))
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
            # Imagen dentro del área, centrada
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
        msg = _fit_lines("Sin datos para el gráfico", fonts["body"], 13.0, CW - 60, 2)
        _draw_lines(canv, ML + 30, box_top + box_h / 2 - 12, msg, fonts["body"], 13.0, palette.muted, align="center", max_w=CW - 60)
    _pdf_slide_callout(canv, section.callout, palette)
    _slide_footer(canv, doc, palette, page, total)


def _pdf_slide_quote(canv, doc: DocumentModel, section: Section, palette: Palette, page: int, total: int) -> None:
    _fill_rect(canv, 0, 0, SLIDE_W, SLIDE_H, palette.surface if palette.is_dark else palette.surface_alt)
    _fill_rect(canv, 0, 0, 16, SLIDE_H, palette.accent)
    fonts = _fonts(palette)
    canv.setFont(fonts["title"], 88)
    canv.setFillColor(_c(palette.accent))
    canv.drawString(80, SLIDE_H - 150, "“")
    quote = _safe(section.title or section.body)
    size = _auto_size(quote, fonts["title"], SLIDE_W - 220, 28.0, 18.0, max_lines=4)
    lines = _fit_lines(quote, fonts["title"], size, SLIDE_W - 220, 4)
    bottom = _draw_lines(canv, 108, 196, lines, fonts["title"], size, palette.text, leading=1.08)
    author = section.subtitle or (section.body if section.title else "")
    rule_y = max(bottom + 16, 338.0)
    _fill_rect(canv, 108, rule_y, 80, 4.7, palette.primary)
    if author:
        author_text = _safe(author)
        if not author_text.startswith("—"):
            author_text = "— " + author_text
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


def _report_styles(palette: Palette, pp: Palette):
    f = _fonts(palette)
    fp = _fonts(pp)
    cov = {
        "tag": ParagraphStyle("cov_tag", fontName=fp["bold"], fontSize=9.5, leading=12, textColor=_c(palette.accent), spaceAfter=10),
        "title": ParagraphStyle("cov_title", fontName=f["title"], fontSize=31, leading=35, textColor=_c(palette.text), spaceAfter=12),
        "subtitle": ParagraphStyle("cov_sub", fontName=fp["body"], fontSize=14, leading=19, textColor=_c(palette.muted), spaceAfter=10),
        "meta": ParagraphStyle("cov_meta", fontName=fp["body"], fontSize=10.5, leading=16, textColor=_c(palette.muted)),
    }
    body = {
        "h": ParagraphStyle("body_h", fontName=fp["title"], fontSize=16.5, leading=20, textColor=_c(pp.primary), spaceBefore=16, spaceAfter=2, keepWithNext=1),
        "toc_h": ParagraphStyle("toc_h", fontName=fp["title"], fontSize=19, leading=24, textColor=_c(pp.primary), spaceAfter=4, keepWithNext=1),
        "toc_item": ParagraphStyle("toc_item", fontName=fp["body"], fontSize=10.5, leading=16, textColor=_c(pp.text), leftIndent=14, firstLineIndent=-14, spaceAfter=4),
        "sub": ParagraphStyle("body_sub", fontName=fp["italic"], fontSize=10.5, leading=14.5, textColor=_c(pp.muted), spaceAfter=8, keepWithNext=1),
        "body": ParagraphStyle("body_p", fontName=fp["body"], fontSize=10.5, leading=15.5, textColor=_c(pp.text), spaceAfter=7, alignment=TA_JUSTIFY),
        "bullet": ParagraphStyle("body_b", fontName=fp["body"], fontSize=10.8, leading=15, textColor=_c(pp.text), leftIndent=16, bulletIndent=2, spaceAfter=5),
        "caption": ParagraphStyle("body_c", fontName=fp["italic"], fontSize=8.6, leading=11.5, textColor=_c(pp.muted), spaceAfter=8),
        "caption_c": ParagraphStyle("body_cc", fontName=fp["italic"], fontSize=8.6, leading=11.5, textColor=_c(pp.muted), spaceAfter=8, alignment=TA_CENTER),
        "callout": ParagraphStyle("body_call", fontName=fp["bold"], fontSize=10.3, leading=14.2, textColor=_c(pp.primary)),
        "metric_val": ParagraphStyle("m_val", fontName=fp["title"], fontSize=23, leading=26, textColor=_c(pp.primary), spaceAfter=2),
        "metric_val_alt": ParagraphStyle("m_val_alt", fontName=fp["title"], fontSize=23, leading=26, textColor=_c(pp.accent), spaceAfter=2),
        "metric_lbl": ParagraphStyle("m_lbl", fontName=fp["body"], fontSize=8.8, leading=11.5, textColor=_c(pp.muted)),
        "quote": ParagraphStyle("quote", fontName=fp["title_italic"], fontSize=17, leading=23, textColor=_c(pp.primary), spaceAfter=4, alignment=TA_CENTER),
        "quote_author": ParagraphStyle("quote_a", fontName=fp["italic"], fontSize=10, leading=14, textColor=_c(pp.muted), alignment=TA_CENTER, spaceAfter=8),
        "cell_head": ParagraphStyle("cell_h", fontName=fp["bold"], fontSize=9.2, leading=11.8, textColor=_c(pp.on_primary)),
        "cell_head_r": ParagraphStyle("cell_hr", fontName=fp["bold"], fontSize=9.2, leading=11.8, textColor=_c(pp.on_primary), alignment=TA_RIGHT),
        "cell": ParagraphStyle("cell", fontName=fp["body"], fontSize=9.0, leading=12.0, textColor=_c(pp.text)),
        "cell_r": ParagraphStyle("cell_r", fontName=fp["body"], fontSize=9.0, leading=12.0, textColor=_c(pp.text), alignment=TA_RIGHT),
        "cell_bold": ParagraphStyle("cell_b", fontName=fp["bold"], fontSize=9.0, leading=12.0, textColor=_c(pp.text)),
        "cell_bold_r": ParagraphStyle("cell_br", fontName=fp["bold"], fontSize=9.0, leading=12.0, textColor=_c(pp.text), alignment=TA_RIGHT),
    }
    return cov, body, f, fp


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
    title = _safe(section.title or ("Cierre" if kind == "closing" else "Sección"))
    items.append(
        Paragraph(
            f'<font color="{pp.accent}">{number:02d}&nbsp;&nbsp;&nbsp;</font>{_markup(section.title or "Sección")}',
            body["h"],
        )
    )
    items.append(HRFlowable(width="100%", thickness=1.1, color=_c(pp.accent), spaceBefore=2, spaceAfter=9))
    if section.subtitle:
        items.append(Paragraph(_markup(section.subtitle), body["sub"]))

    if kind == "quote":
        quote = section.title or section.body
        items.append(Spacer(1, 6))
        items.append(Paragraph(f"“{_markup(quote)}”", body["quote"]))
        items.append(HRFlowable(width="22%", thickness=1.6, color=_c(pp.accent), spaceBefore=2, spaceAfter=8, hAlign="CENTER"))
        if section.subtitle:
            items.append(Paragraph(_markup("— " + section.subtitle), body["quote_author"]))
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

    # Métricas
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
            items.append(Paragraph(_markup(bullet), body["bullet"], bulletText="•"))

    # Cuerpo
    if section.body.strip():
        paragraphs = [p.strip() for p in section.body.replace("\r\n", "\n").split("\n") if p.strip()]
        for para in paragraphs:
            items.append(Paragraph(_markup(para), body["body"]))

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

    # Gráfico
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
                        f"Se muestran las primeras 28 filas de {total_rows}. El libro .xlsx contiene la hoja completa con fórmulas y gráfico nativo.",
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
        items.append(Paragraph("Esta hoja no tiene datos todavía.", body["body"]))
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
            left = "  ·  ".join(x for x in (doc.title, doc.company) if x)
            canv.setFont(fonts_p["body"], 8.0)
            canv.setFillColor(_c(pp.muted))
            canv.drawString(1.9 * cm, 1.0 * cm, safe_short(left, 100))
            canv.drawRightString(A4[0] - 1.9 * cm, 1.0 * cm, f"Página {max(1, document.page - 1)}")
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
        "presentation": "PRESENTACIÓN",
        "report": "INFORME EJECUTIVO",
        "spreadsheet": "MODELO FINANCIERO",
        "pack": "DOCUMENTO EJECUTIVO",
    }.get(doc.focus, "DOCUMENTO")
    story.append(Spacer(1, 2.0 * cm))
    story.append(Paragraph(_markup(focus_tag), cov["tag"]))
    story.append(Paragraph(_markup((doc.title or "Documento sin título")[:150]), cov["title"]))
    story.append(HRFlowable(width="38%", thickness=2.2, color=_c(palette.accent), spaceBefore=2, spaceAfter=13, hAlign="LEFT"))
    if doc.subtitle:
        story.append(Paragraph(_markup(doc.subtitle[:340]), cov["subtitle"]))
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
        toc_entries.append(s.title or "Sección")
    for sheet in doc.sheets:
        toc_entries.append(f"Hoja Excel · {sheet.title or sheet.name}")

    if not body_sections and not doc.sheets:
        story.append(Paragraph(_markup(doc.title), body["h"]))
        story.append(HRFlowable(width="100%", thickness=1.1, color=_c(pp.accent), spaceBefore=2, spaceAfter=9))
        story.append(Paragraph(_markup("Este documento todavía no tiene contenido. Añade secciones en el Editor de DocuStudio Pro y vuelve a exportar."), body["body"]))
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
# API pública
# ---------------------------------------------------------------------------


def export_pdf(
    doc_model: DocumentModel,
    out_path: str,
    mode: str = "report",
    session_dir: str | Path | None = None,
) -> str:
    """Exporta el documento a PDF.

    mode: "report" (A4) o "slides" (16:9).
    """
    doc = doc_model.normalized()
    palette, from_template = resolve_document_palette(doc)
    if not from_template:
        palette = get_palette(doc.palette)
    session = Path(session_dir) if session_dir else Path(os.environ.get("TEMP", ".")) / "DocuStudioPro" / "tmp_pdf"
    session.mkdir(parents=True, exist_ok=True)
    mode_key = (mode or "report").strip().lower()
    if mode_key in ("slides", "slide", "diapositivas", "16:9"):
        return _export_slides_pdf(doc, out_path, palette, session)
    return _export_report_pdf(doc, out_path, palette, session)
