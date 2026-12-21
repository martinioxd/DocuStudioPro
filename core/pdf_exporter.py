"""Exportador a PDF sin necesidad de Office (reportlab).

Fachada de compatibilidad: la implementación vive en ``core.pdf``.
"""

from __future__ import annotations

import os
from pathlib import Path

from core.models import DocumentModel
from core.palettes import get_palette, resolve_document_palette
from core.pdf.report_builder import _export_report_pdf
from core.pdf.slides_builder import _export_slides_pdf
from core.pdf.styles import (
    _apply_min_widths,
    _auto_size,
    _c,
    _cover_crop,
    _draw_image_contain,
    _draw_image_cover,
    _draw_lines,
    _fill_rect,
    _fit_lines,
    _fonts,
    _image_size,
    _looks_numeric,
    _markup,
    _oval,
    _round_rect,
    _safe,
    _slide_footer,
    _wrap_lines,
    safe_short,
)

__all__ = ["export_pdf", "safe_short"]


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
