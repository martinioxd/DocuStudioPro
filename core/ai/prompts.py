"""Prompts, tone rules and JSON schema for AI generation."""

from __future__ import annotations

import os
from typing import Any

from core.models import Brief

# ---------------------------------------------------------------------------
# Catálogo de opciones
# ---------------------------------------------------------------------------

PROVIDERS: dict[str, str] = {
    "manual": "Manual (sin API)",
    "gemini": "Google Gemini",
    "openai": "OpenAI",
    "groq": "Groq",
}

TONE_LABELS: dict[str, str] = {
    "simple": "Simple / Directo",
    "ejecutivo": "Profesional / Ejecutivo",
    "natural": "Natural / Conversacional",
    "persuasivo": "Persuasivo (Pitch)",
}

TONE_DESCRIPTIONS: dict[str, str] = {
    "simple": "Frases cortas, vocabulario cotidiano, cero adornos.",
    "ejecutivo": "Lenguaje de dirección: decisiones, cifras y plazos.",
    "natural": "Como una conversación con un colega, en primera persona.",
    "persuasivo": "Pitch con urgencia, beneficio claro y llamada a la acción.",
}

FOCUS_LABELS: dict[str, str] = {
    "presentation": "Presentación",
    "report": "Informe ejecutivo",
    "spreadsheet": "Libro de Excel",
    "pack": "Paquete completo",
}

FOCUS_DESCRIPTIONS: dict[str, str] = {
    "presentation": "Diapositivas 16:9 con notas del orador.",
    "report": "Informe con portada, secciones y tablas.",
    "spreadsheet": "Modelo con fórmulas reales y gráficos.",
    "pack": "Narrativa + libro Excel listos para todo.",
}

DEFAULT_MODELS: dict[str, str] = {
    "gemini": os.getenv("DOCUSTUDIO_GEMINI_MODEL", "gemini-2.5-flash"),
    "openai": os.getenv("DOCUSTUDIO_OPENAI_MODEL", "gpt-4o-mini"),
    "groq": os.getenv("DOCUSTUDIO_GROQ_MODEL", "llama-3.3-70b-versatile"),
}

API_KEY_URLS: dict[str, str] = {
    "gemini": "https://aistudio.google.com/apikey",
    "openai": "https://platform.openai.com/api-keys",
    "groq": "https://console.groq.com/keys",
    "unsplash": "https://unsplash.com/developers",
    "pexels": "https://www.pexels.com/api/",
}

TONE_INSTRUCTIONS: dict[str, str] = {
    "simple": "Frases cortas y directas. Vocabulario cotidiano. Cero adornos ni tecnicismos.",
    "ejecutivo": "Lenguaje profesional de dirección. Concreto, orientado a decisiones, cifras y plazos.",
    "natural": "Como si lo explicaras a un colega en una reunión. Cercano, en primera persona del plural, sin tecnicismos innecesarios.",
    "persuasivo": "Pitch: urgencia, beneficio claro y llamada a la acción. Sin exageraciones vacías.",
}


def default_model(provider: str) -> str:
    return DEFAULT_MODELS.get(provider, "")


def template_kind_from_path(path: str | None) -> str:
    ext = os.path.splitext((path or "").strip())[1].lower().lstrip(".")
    return ext if ext in ("pptx", "docx") else ""



# ---------------------------------------------------------------------------
# Esquema JSON esperado del modelo
# ---------------------------------------------------------------------------

_JSON_SCHEMA_EXAMPLE = """
{
  "title": "Título del documento",
  "subtitle": "Subtítulo breve",
  "sections": [
    {
      "kind": "content",
      "layout": "auto",
      "title": "Título orientado a resultados",
      "subtitle": "Una línea opcional",
      "bullets": ["Máximo 8 palabras", "Máximo 8 palabras", "Máximo 8 palabras"],
      "body": "Párrafo de 2 a 4 frases para informes.",
      "callout": "Idea clave en una frase.",
      "notes": "Notas del orador: explicación larga, ejemplo o transición.",
      "image_caption": "",
      "metrics": [{"value": "+25%", "label": "Qué mide"}],
      "table": {"headers": ["Col A", "Col B"], "rows": [["dato", "dato"]], "caption": ""},
      "chart": {"chart_type": "bar", "title": "Título", "categories": ["Ene", "Feb"], "series": [{"name": "Serie", "values": [10, 20]}]}
    }
  ],
  "sheets": [
    {
      "name": "Modelo",
      "title": "Título de la hoja",
      "subtitle": "Explicación breve",
      "headers": ["Mes", "Unidades", "Precio", "Ingresos"],
      "rows": [["Ene", 100, 49, "=B2*C2"], ["Feb", 110, 49, "=B3*C3"], ["TOTAL", "=SUM(B2:B3)", "", "=SUM(D2:D3)"]],
      "column_formats": {"Mes": "text", "Unidades": "integer", "Precio": "currency", "Ingresos": "currency"},
      "total_rows": [2],
      "chart": {"chart_type": "bar", "title": "Ingresos por mes", "category_col": "Mes", "series_cols": ["Ingresos"]}
    }
  ]
}
""".strip()


def _focus_instruction(brief: Brief) -> str:
    n = brief.num_sections
    if brief.focus == "presentation":
        return (
            f"Genera SOLO 'sections' (deja 'sheets' como lista vacía). Número total de secciones: {n}. "
            "La primera sección debe ser kind='cover' (title = título del documento; subtitle = gancho breve) y la última "
            "kind='closing' (título orientado a la acción y 3 bullets). Las intermedias son kind='content'; usa también "
            "kind='metrics' (con 'metrics' de 3 o 4 elementos), kind='table' (tabla de 3 a 5 columnas por 3 a 6 filas) o "
            "kind='chart' (con 'chart' de datos numéricos realistas) cuando aporten. Cada sección debe tener 'notes' con "
            "2 o 3 frases de lo que se diría en voz alta. Rellena 'body' solo si aporta una frase de apoyo."
        )
    if brief.focus == "report":
        return (
            f"Genera SOLO 'sections' (deja 'sheets' como lista vacía). Número de secciones: {n}. No incluyas portada "
            "como sección (el título va en 'title'). Cada sección es kind='content' (puedes usar kind='metrics', 'table' o "
            "'chart' en una o dos secciones). Todas llevan 'body' de 2 a 4 frases, 'callout' con la idea clave y 'notes' "
            "opcional. Los 'bullets' son opcionales: si los usas, máximo 3 de 8 palabras."
        )
    if brief.focus == "spreadsheet":
        return (
            "Genera SOLO 'sheets' (deja 'sections' como lista vacía): exactamente 2 hojas. Cada hoja lleva headers, rows, "
            "column_formats (text, number, currency, percent o integer), total_rows (índices 0-based de filas de totales) y "
            "chart con category_col y series_cols. IMPORTANTE: los encabezados ocupan la fila 1 de Excel y los datos empiezan "
            "en la fila 2; las fórmulas deben usar esas referencias (por ejemplo =B2*C2, =SUM(D2:D7), =AVERAGE(D2:D7)). "
            "Incluye al menos una hoja con columnas calculadas con fórmulas y filas TOTAL y PROMEDIO. Los valores numéricos "
            "de los supuestos van como números; las fórmulas como texto que empieza por '='."
        )
    return (
        f"Genera 'sections' y 'sheets'. En 'sections': {n} secciones kind='content' sin portada (el título va en 'title'), "
        "cada una con 'body' de 2 a 4 frases y 'callout'; puedes usar kind='metrics' o 'table' en una o dos. En 'sheets': "
        "exactamente 2 hojas con fórmulas reales (encabezados en la fila 1, datos desde la fila 2), formatos por columna, "
        "filas de totales y un gráfico nativo por hoja."
    )


def _build_prompts(brief: Brief) -> tuple[str, str]:
    system = (
        "Eres un redactor senior de documentos ejecutivos en español. Escribes como una persona experta: claro, concreto y sin clichés.\n"
        "Reglas obligatorias:\n"
        f"- Tono: {TONE_LABELS.get(brief.tone, brief.tone)}. {TONE_INSTRUCTIONS.get(brief.tone, '')}\n"
        "- Una sola idea por diapositiva o sección. Títulos orientados a resultados (máximo 9 palabras); nunca uses "
        "'Introducción', 'Conclusiones', 'Resultados' a secas ni preguntas genéricas.\n"
        "- Máximo 3 bullets por sección y cada bullet con 8 palabras o menos. Las explicaciones largas van en 'notes' "
        "(Notas del Orador) o en 'body' si es un informe.\n"
        "- Prohibidas estas palabras y expresiones (y sus variantes): crucial, potenciar, robusto, sinergia, "
        "'en el dinámico mundo actual', 'cabe destacar', 'en conclusión', 'en resumen', 'sin lugar a dudas', "
        "'en última instancia', 'de cara al futuro', 'un abanico de', 'transformador', 'revolucionario', 'de vanguardia', 'holístico'.\n"
        "- Nada de relleno corporativo. Cada frase aporta un dato, una decisión o un paso concreto.\n"
        "- Escribe todo en español. Si faltan datos, usa cifras de ejemplo plausibles y indícalo en 'notes'.\n"
        "- Devuelve EXCLUSIVAMENTE un objeto JSON válido, sin markdown ni texto adicional, con esta forma:\n"
        + _JSON_SCHEMA_EXAMPLE
    )
    context = brief.context.strip()
    context_block = f"\nContexto o datos aportados por el usuario (úsalos como base real):\n{context[:3500]}\n" if context else ""
    user = (
        f"Tema: {brief.topic}\n"
        f"Audiencia: {brief.audience or 'no especificada'}\n"
        f"Objetivo: {brief.objective or 'no especificado'}\n"
        f"Tipo de documento: {FOCUS_LABELS.get(brief.focus, brief.focus)}\n"
        f"Número de secciones: {brief.num_sections}\n"
        f"{context_block}\n"
        f"Instrucción de estructura: {_focus_instruction(brief)}\n"
        "Rellena solo lo que uses: no inventes tablas, métricas o gráficos en secciones que no los necesiten. "
        "Devuelve el JSON ahora."
    )
    return system, user


