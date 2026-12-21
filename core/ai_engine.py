"""Motor de generación de DocuStudio Pro.

Fachada de compatibilidad: la implementación vive en ``core.ai``.
"""

from __future__ import annotations

from dataclasses import replace

from core import anti_ia
from core.markdown_parser import InputParseError, parse_universal_input
from core.models import Brief, DocumentModel, slugify_filename
from core.palettes import get_palette

from core.ai.local_generator import (
    _all,
    _by_tone,
    _capitalize,
    _closing_section,
    _context_section,
    _cover_section,
    _cover_subtitle,
    _default_title,
    _fmt,
    _manual_document,
    _next_months,
    _section_from_blueprint,
    _split_sentences,
    _today_es,
    blank_sheet,
    build_default_sheets,
    create_blank_document,
)
from core.ai.prompts import (
    API_KEY_URLS,
    DEFAULT_MODELS,
    FOCUS_DESCRIPTIONS,
    FOCUS_LABELS,
    PROVIDERS,
    TONE_DESCRIPTIONS,
    TONE_INSTRUCTIONS,
    TONE_LABELS,
    _JSON_SCHEMA_EXAMPLE,
    _build_prompts,
    _focus_instruction,
    default_model,
    template_kind_from_path,
)
from core.ai.providers import (
    AIEngineError,
    _call_gemini,
    _call_groq,
    _call_openai,
    _call_provider,
    _document_from_raw,
    _friendly_error,
    _parse_json,
    _resolve_col,
    _sheet_from_llm,
)

__all__ = [
    "AIEngineError",
    "API_KEY_URLS",
    "DEFAULT_MODELS",
    "FOCUS_DESCRIPTIONS",
    "FOCUS_LABELS",
    "PROVIDERS",
    "TONE_DESCRIPTIONS",
    "TONE_INSTRUCTIONS",
    "TONE_LABELS",
    "apply_anti_ia",
    "blank_sheet",
    "build_default_sheets",
    "create_blank_document",
    "default_model",
    "export_filename",
    "generate",
    "generate_from_input",
    "json_template_example",
    "palette_name_for",
    "template_kind_from_path",
]


def generate(
    brief: Brief,
    provider: str = "manual",
    api_key: str = "",
    model: str = "",
) -> DocumentModel:
    """Genera un DocumentModel completo (manual o con IA) y aplica el filtro Anti-IA."""
    brief = brief.normalized()
    if not brief.topic:
        raise AIEngineError("Escribe el tema del documento para poder generar.")
    brief = replace(brief, template_kind=brief.template_kind or template_kind_from_path(brief.template_path))
    provider = (provider or "manual").strip().lower()
    if provider not in PROVIDERS:
        provider = "manual"

    if provider == "manual":
        doc = _manual_document(brief)
        doc.provider = "manual"
    else:
        key = (api_key or "").strip()
        if not key:
            raise AIEngineError(
                f"Falta la API Key de {PROVIDERS[provider]}. Pégala en el campo correspondiente o cambia a «Manual (sin API)»."
            )
        chosen_model = (model or "").strip() or default_model(provider)
        text = _call_provider(provider, key, chosen_model, brief)
        raw = _parse_json(text)
        doc = _document_from_raw(raw, brief, provider)
        doc.provider = provider

    doc.template_path = brief.template_path
    doc.template_kind = brief.template_kind or template_kind_from_path(brief.template_path)
    changes = anti_ia.apply_anti_ia(doc)
    doc.filter_log = changes
    return doc


def apply_anti_ia(doc: DocumentModel) -> list[str]:
    """Atajo para relanzar el filtro Anti-IA desde la interfaz."""
    return anti_ia.apply_anti_ia(doc)


def json_template_example() -> str:
    """Devuelve la plantilla JSON compatible para pegar en el cuadro universal."""
    return _JSON_SCHEMA_EXAMPLE


def generate_from_input(raw_text: str, brief: Brief | None = None) -> DocumentModel:
    """Genera un DocumentModel 100% local a partir de texto libre, Markdown o JSON."""
    active_brief = (brief or Brief()).normalized()
    try:
        doc = parse_universal_input(raw_text, active_brief)
    except InputParseError as exc:
        raise AIEngineError(str(exc)) from exc
    doc.template_path = active_brief.template_path
    doc.template_kind = active_brief.template_kind or template_kind_from_path(active_brief.template_path)
    doc.filter_log = anti_ia.apply_anti_ia(doc)
    return doc


def export_filename(doc: DocumentModel, extension: str, suffix: str = "") -> str:
    """Nombre de archivo sugerido para los diálogos de guardado."""
    base = slugify_filename(doc.title or "documento")
    ext = extension.lstrip(".").lower()
    tail = f"_{suffix}" if suffix else ""
    return f"{base}{tail}.{ext}"


def palette_name_for(doc: DocumentModel) -> str:
    return get_palette(doc.palette).name
