"""Provider calls, response parsing and model-to-document normalization."""

from __future__ import annotations

import json
import re
from typing import Any

from core.models import Brief, ChartSpec, DocumentModel, Section, SheetModel, TableData
from core.ai.prompts import (
    API_KEY_URLS,
    FOCUS_LABELS,
    PROVIDERS,
    _build_prompts,
    _focus_instruction,
    default_model,
    template_kind_from_path,
)
from core.ai.local_generator import (
    _capitalize,
    _closing_section,
    _context_section,
    _cover_section,
    _cover_subtitle,
    _default_title,
    _today_es,
    build_default_sheets,
)


class AIEngineError(Exception):
    """Error controlado con mensaje listo para mostrar a la persona usuaria."""


def _friendly_error(provider: str, exc: Exception, model: str) -> str:
    raw = str(exc) or exc.__class__.__name__
    low = raw.lower()
    base = PROVIDERS.get(provider, provider)
    if any(k in low for k in ("api key", "api_key", "unauthorized", "401", "invalid authentication", "invalid x-api-key", "permission denied", "403")):
        return f"{base}: la API Key no es válida o no tiene permisos. Revísala en {API_KEY_URLS.get(provider, '')}."
    if any(k in low for k in ("quota", "rate limit", "429", "resource_exhausted", "too many requests", "insufficient_quota")):
        return f"{base}: se alcanzó el límite de uso o la cuota de la clave. Espera unos minutos o revisa tu plan."
    if any(k in low for k in ("not found", "404", "does not exist", "model_not_found", "unknown model")):
        return f"{base}: el modelo «{model}» no está disponible con esta clave. Prueba con otro nombre de modelo."
    if any(k in low for k in ("timeout", "timed out", "deadline", "connection", "network", "getaddrinfo", "ssl")):
        return f"{base}: no se pudo conectar (revisa internet o inténtalo de nuevo). Detalle: {raw[:160]}"
    if any(k in low for k in ("safety", "blocked", "content policy")):
        return f"{base}: la solicitud fue bloqueada por las políticas del proveedor. Reformula el tema o usa el modo manual."
    return f"{base}: error al generar. Detalle: {raw[:260]}"


def _call_gemini(api_key: str, model: str, system: str, user: str) -> str:
    from google import genai
    from google.genai import types

    client = genai.Client(api_key=api_key)
    response = client.models.generate_content(
        model=model,
        contents=user,
        config=types.GenerateContentConfig(
            system_instruction=system,
            response_mime_type="application/json",
            temperature=0.75,
        ),
    )
    text = getattr(response, "text", None)
    if not text:
        try:
            text = "".join(part.text for part in response.candidates[0].content.parts if getattr(part, "text", None))
        except Exception:
            text = ""
    return text or ""


def _call_openai(api_key: str, model: str, system: str, user: str) -> str:
    from openai import OpenAI

    client = OpenAI(api_key=api_key, timeout=90.0, max_retries=1)
    response = client.chat.completions.create(
        model=model,
        messages=[{"role": "system", "content": system}, {"role": "user", "content": user}],
        response_format={"type": "json_object"},
        temperature=0.75,
    )
    return (response.choices[0].message.content or "").strip()


def _call_groq(api_key: str, model: str, system: str, user: str) -> str:
    from groq import Groq

    client = Groq(api_key=api_key, timeout=90.0, max_retries=1)
    response = client.chat.completions.create(
        model=model,
        messages=[{"role": "system", "content": system}, {"role": "user", "content": user}],
        response_format={"type": "json_object"},
        temperature=0.75,
    )
    return (response.choices[0].message.content or "").strip()


def _call_provider(provider: str, api_key: str, model: str, brief: Brief) -> str:
    system, user = _build_prompts(brief)
    try:
        if provider == "gemini":
            return _call_gemini(api_key, model, system, user)
        if provider == "openai":
            return _call_openai(api_key, model, system, user)
        if provider == "groq":
            return _call_groq(api_key, model, system, user)
    except AIEngineError:
        raise
    except Exception as exc:
        raise AIEngineError(_friendly_error(provider, exc, model)) from exc
    raise AIEngineError(f"Proveedor no soportado: {provider}")


def _parse_json(text: str) -> dict[str, Any]:
    raw = (text or "").strip()
    if not raw:
        raise AIEngineError("El modelo devolvió una respuesta vacía. Inténtalo de nuevo.")
    raw = re.sub(r"^```(?:json)?\s*", "", raw, flags=re.IGNORECASE)
    raw = re.sub(r"\s*```$", "", raw)
    try:
        data = json.loads(raw)
    except json.JSONDecodeError:
        start = raw.find("{")
        end = raw.rfind("}")
        if start < 0 or end <= start:
            raise AIEngineError("La respuesta del modelo no es un JSON válido. Inténtalo de nuevo.")
        candidate = raw[start : end + 1]
        candidate = re.sub(r",\s*([}\]])", r"\1", candidate)  # comas finales
        try:
            data = json.loads(candidate)
        except json.JSONDecodeError as exc:
            raise AIEngineError("La respuesta del modelo no es un JSON válido. Inténtalo de nuevo.") from exc
    if not isinstance(data, dict):
        raise AIEngineError("La respuesta del modelo no tiene el formato esperado.")
    return data


def _resolve_col(value: Any, headers: list[str]) -> int | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        idx = int(value)
        return idx if 0 <= idx < len(headers) else None
    if isinstance(value, str):
        text = value.strip()
        if text.isdigit():
            idx = int(text)
            return idx if 0 <= idx < len(headers) else None
        for i, h in enumerate(headers):
            if h.strip().lower() == text.lower():
                return i
    return None


def _sheet_from_llm(raw: Any, used_names: list[str]) -> SheetModel | None:
    if not isinstance(raw, dict):
        return None
    headers = [str(h).strip() for h in (raw.get("headers") or []) if str(h).strip()]
    rows_raw = raw.get("rows") or []
    if not headers and not rows_raw:
        return None
    formats_raw = raw.get("column_formats") or {}
    if isinstance(formats_raw, list):
        formats_raw = {str(i): v for i, v in enumerate(formats_raw)}
    if not isinstance(formats_raw, dict):
        formats_raw = {}
    if not headers:
        width = max((len(r) for r in rows_raw if isinstance(r, (list, tuple))), default=3)
        headers = [f"Columna {i + 1}" for i in range(width)]
    column_formats: dict[str, str] = {}
    for key, value in formats_raw.items():
        idx = _resolve_col(key, headers)
        if idx is not None:
            column_formats[headers[idx]] = str(value).strip().lower()
    chart_raw = raw.get("chart")
    chart: ChartSpec | None = None
    if isinstance(chart_raw, dict):
        cat_idx = _resolve_col(chart_raw.get("category_col"), headers)
        if cat_idx is None and "category_col" not in chart_raw:
            cat_idx = 0
        series_cols: list[int] = []
        for c in chart_raw.get("series_cols") or []:
            idx = _resolve_col(c, headers)
            if idx is not None and idx not in series_cols:
                series_cols.append(idx)
        if cat_idx is None:
            cat_idx = 0
        chart = ChartSpec(
            chart_type=str(chart_raw.get("chart_type", "bar")),
            title=str(chart_raw.get("title", "")),
            category_col=cat_idx,
            series_cols=series_cols or ([1] if len(headers) > 1 else [0]),
        )
    sheet = SheetModel(
        name=str(raw.get("name") or f"Hoja {len(used_names) + 1}"),
        title=str(raw.get("title") or ""),
        subtitle=str(raw.get("subtitle") or ""),
        headers=headers,
        rows=rows_raw,
        column_formats=column_formats,
        total_rows=raw.get("total_rows") or [],
        chart=chart,
    )
    return sheet.normalized(used_names=used_names)


def _document_from_raw(raw: dict[str, Any], brief: Brief, provider: str) -> DocumentModel:
    tone = brief.tone
    focus = brief.focus
    default_title = _capitalize(brief.title) if brief.title else _capitalize(_default_title(brief))
    title = str(raw.get("title") or "").strip() or default_title
    if focus == "spreadsheet":
        title = default_title
    subtitle = str(raw.get("subtitle") or "").strip()
    if focus == "presentation" and not subtitle:
        subtitle = _cover_subtitle(tone)

    raw_sections = raw.get("sections") or []
    if not isinstance(raw_sections, list):
        raw_sections = []
    sections: list[Section] = []
    for item in raw_sections[:16]:
        if not isinstance(item, dict):
            continue
        try:
            sections.append(Section.from_dict(item))
        except Exception:
            continue

    if focus == "presentation":
        if sections and sections[0].kind != "cover":
            sections.insert(0, _cover_section(brief, title))
        if sections:
            # Quitar portadas duplicadas intermedias
            seen_cover = False
            cleaned: list[Section] = []
            for s in sections:
                if s.kind == "cover":
                    if seen_cover:
                        continue
                    seen_cover = True
                cleaned.append(s)
            sections = cleaned
        if not sections:
            raise AIEngineError("El modelo no devolvió secciones. Inténtalo de nuevo o usa el modo manual.")
        if sections[-1].kind != "closing":
            sections.append(_closing_section(brief))
    elif focus in ("report", "pack"):
        # Los informes usan la portada del documento, no una sección de portada
        sections = [s for s in sections if s.kind != "cover"]
        if sections and sections[-1].kind == "closing":
            sections[-1].kind = "content"
        if focus == "report" and not sections:
            raise AIEngineError("El modelo no devolvió secciones. Inténtalo de nuevo o usa el modo manual.")

    used_names: list[str] = []
    sheets: list[SheetModel] = []
    raw_sheets = raw.get("sheets") or []
    if isinstance(raw_sheets, list):
        for item in raw_sheets[:5]:
            sheet = _sheet_from_llm(item, used_names)
            if sheet is not None:
                sheets.append(sheet)
                used_names.append(sheet.name)

    if focus in ("spreadsheet", "pack") and not sheets:
        if focus == "spreadsheet":
            raise AIEngineError("El modelo no devolvió hojas de cálculo válidas. Inténtalo de nuevo o usa el modo manual.")
        sheets = build_default_sheets(brief.topic, tone, brief.context)
    if focus == "spreadsheet":
        sections = []
    if focus not in ("spreadsheet", "pack"):
        sheets = []

    doc = DocumentModel(
        title=title,
        subtitle=subtitle or (_cover_subtitle(tone) if focus == "presentation" else ""),
        author=brief.author,
        company=brief.company,
        date=_today_es(),
        client=brief.client,
        tone=tone,
        palette=brief.palette,
        focus=focus,
        provider=provider,
        template_path=brief.template_path,
        template_kind=brief.template_kind or template_kind_from_path(brief.template_path),
        sections=sections,
        sheets=sheets,
    )
    return doc.normalized()


# ---------------------------------------------------------------------------
# API pública
# ---------------------------------------------------------------------------


