"""Shared PDF styles, constants and drawing helpers."""

from __future__ import annotations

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

from core.models import DocumentModel
from core.palettes import Palette, normalize_hex

# ---------------------------------------------------------------------------
# Saneamiento de texto para fuentes integradas (WinAnsi / cp1252)
# ---------------------------------------------------------------------------

_REPLACEMENTS: dict[str, str] = {
    "Ôåö": "<->",
    "ÔçÆ": "=>",
    "ÔçÉ": "<=",
    "Ô£ô": "OK",
    "Ô£ö": "OK",
    "Ô£ù": "x",
    "Ô£ÿ": "x",
    "Ôÿà": "*",
    "Ôÿå": "*",
    "ÔûÂ": ">",
    "Ôû║": ">",
    "ÔùÅ": "ÔÇó",
    "Ôû¬": "ÔÇó",
    "Ôùª": "ÔÇó",
    "\u00a0": " ",
    "\u200b": "",
    "\u200c": "",
    "\u200d": "",
    "\ufeff": "",
    "\u202f": " ",
    "\u2009": " ",
    "\u2007": " ",
    "ÔëÑ": ">=",
    "Ôëñ": "<=",
    "Ôëê": "Ôëê",
    "Ôëá": "!=",
    "Ôê×": "infinito",
    "Ôäó": "TM",
    "Ôäû": "N┬║",
    "┬¢": "1/2",
    "┬╝": "1/4",
    "┬¥": "3/4",
    "­ƒƒó": "",
    "­ƒö┤": "",
    "Ô£à": "OK",
    "ÔØî": "x",
    "ÔÜí": "",
    "­ƒöÑ": "",
    "­ƒÆí": "",
    "­ƒôê": "",
    "­ƒôë": "",
    "­ƒôè": "",
    "­ƒÜÇ": "",
    "­ƒÄ»": "",
    "­ƒÆ╝": "",
    "­ƒôî": "",
    "­ƒæë": "->",
}


def _safe(text: Any) -> str:
    """Convierte a texto imprimible en cp1252 (fuentes est├índar de PDF)."""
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
    # Limpiar espacios dobles sin tocar saltos de l├¡nea
    s = re.sub(r"[ \t]{2,}", " ", s)
    return s.strip()


def _c(color: str) -> HexColor:
    return HexColor(normalize_hex(color))


def _apply_min_widths(widths: list[float], total: float, min_w: float) -> list[float]:
    """Reparte el ancho proporcionalmente pero garantizando un m├¡nimo por columna."""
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
    raw = str(value or "").strip().replace("Ôé¼", "").replace("$", "").replace("%", "").replace(" ", "")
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
    """Escapa XML y convierte **negrita** y saltos de l├¡nea a marcado de Paragraph."""
    s = _safe(text)
    s = escape(s)
    parts = s.split("**")
    s = "".join((p if i % 2 == 0 else f"<b>{p}</b>") for i, p in enumerate(parts))
    return s.replace("\n", "<br/>")


# ---------------------------------------------------------------------------
# Im├ígenes: recorte para rellenar (slides)
# ---------------------------------------------------------------------------


def _image_size(path: str) -> tuple[int, int] | None:
    try:
        with PILImage.open(path) as img:
            return img.size
    except Exception:
        return None


def _cover_crop(src: str, target_w_pt: float, target_h_pt: float, dest_dir: Path, tag: str) -> str | None:
    """Recorta una imagen al ratio del destino (relleno tipo ┬½cover┬╗) y la guarda como JPEG."""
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
    """Parte texto en l├¡neas que caben en `max_w` puntos."""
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
                    # Palabra m├ís larga que la caja: partir por caracteres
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
    """Dibuja l├¡neas con `top` como borde superior. Devuelve el borde inferior."""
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
        while last and pdfmetrics.stringWidth(last + "ÔÇª", font, size) > w:
            last = last[:-1]
        lines[-1] = last.rstrip() + "ÔÇª"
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
        left = f"{doc.title}  ┬À  {doc.company}" if doc.title else doc.company
    left = safe_short(left, 86)
    canv.setFont(fonts["body"], 7.6)
    canv.setFillColor(_c(palette.muted))
    canv.drawString(x, SLIDE_H - FOOTER_TOP - 8, left)
    canv.drawRightString(x + w, SLIDE_H - FOOTER_TOP - 8, f"{page:02d} / {total:02d}")


def safe_short(text: str, limit: int) -> str:
    s = _safe(text)
    if len(s) <= limit:
        return s
    return s[: limit - 1].rstrip() + "ÔÇª"


# ---------------------------------------------------------------------------


# ---------------------------------------------------------------------------
# Estilos ReportLab del informe A4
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
