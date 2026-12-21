"""Filtro Anti-IA: redacción humana y límites cognitivos.

Se aplica siempre después de generar (con IA o en modo manual) y puede
relanzarse desde el editor. Es determinista y no depende del proveedor.

Reglas que impone:
1. Elimina clichés de IA ("crucial", "potenciar", "robusto", "sinergia",
   "en el dinámico mundo actual", "cabe destacar", "en conclusión", etc.).
2. Títulos orientados a resultados (reescribe títulos genéricos).
3. 1 idea por diapositiva: máximo 3 bullets.
4. Cada bullet, 8 palabras como máximo; el texto largo va a Notas del Orador.
"""

from __future__ import annotations

import re
import unicodedata
from typing import Any, Iterable

from core.models import DocumentModel, Section, TableData

MAX_BULLETS = 3
MAX_BULLET_WORDS = 8

# Frases prohibidas que se auditan (en minúsculas)
BANNED_CANONICAL: tuple[str, ...] = (
    "crucial",
    "cruciales",
    "potenciar",
    "potenciando",
    "potenciado",
    "potenciada",
    "potenciamos",
    "potencian",
    "potencializar",
    "robusto",
    "robusta",
    "robustos",
    "robustas",
    "robustez",
    "robustecer",
    "sinergia",
    "sinergias",
    "sinérgico",
    "sinérgica",
    "en el dinámico mundo actual",
    "en el dinámico mundo",
    "en el dinámico entorno",
    "entorno tecnológico actual",
    "es fundamental destacar",
    "cabe señalar que",
    "resulta imperativo subrayar",
    "a través de un enfoque integral",
    "sin precedentes",
    "por otro lado",
    "paradigmas tradicionales",
    "ventaja competitiva sostenible",
    "frente a los desafíos del",
    "mercado contemporáneo",
    "factor determinante",
    "era digital",
    "cabe destacar",
    "en conclusión",
    "en resumen",
    "en síntesis",
    "es importante destacar",
    "sin lugar a dudas",
    "en última instancia",
    "juega un papel fundamental",
    "juega un papel clave",
    "de cara al futuro",
    "llevar al siguiente nivel",
    "aprovechar al máximo",
    "dar un paso más allá",
    "un abanico de",
    "una amplia gama de",
    "de vanguardia",
    "transformador",
    "transformadora",
    "revolucionario",
    "revolucionaria",
    "holístico",
    "holística",
    "paradigma",
    "paradigmas",
    "en el mundo actual",
    "en la era digital",
)

# Muletillas que se eliminan por completo (con su coma o dos puntos opcional)
_FILLER_PATTERNS: list[tuple[str, re.Pattern[str]]] = [
    (
        "muletilla de cierre",
        re.compile(
            r"(?:,\s*)?\b(?:en\s+conclusi[oó]n|en\s+resumen|en\s+s[ií]ntesis|para\s+concluir|"
            r"para\s+finalizar|en\s+definitiva|en\s+[uú]ltima\s+instancia|resumiendo)\s*[,:]?\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "muletilla de énfasis",
        re.compile(
            r"(?:,\s*)?\b(?:cabe\s+destacar(?:\s+que)?|cabe\s+se[ñn]alar(?:\s+que)?|"
            r"es\s+importante\s+destacar(?:\s+que)?|es\s+fundamental\s+destacar(?:\s+que)?|"
            r"resulta\s+imperativo\s+subrayar(?:\s+que)?|"
            r"es\s+crucial\s+destacar(?:\s+que)?|es\s+necesario\s+destacar(?:\s+que)?|"
            r"conviene\s+destacar(?:\s+que)?|conviene\s+se[ñn]alar(?:\s+que)?|"
            r"por\s+otro\s+lado\s*[,:]?|"
            r"no\s+cabe\s+duda(?:\s+de)?\s+que|sin\s+lugar\s+a\s+dudas\s*,?|"
            r"sin\s+duda\s+alguna\s*,?)\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "muletilla de época",
        re.compile(
            r"(?:,\s*)?\b(?:en\s+el\s+din[aá]mico\s+entorno(?:\s+tecnol[oó]gico)?\s+(?:actual|empresarial|de\s+hoy|laboral)|"
            r"en\s+el\s+din[aá]mico\s+entorno|entorno\s+tecnol[oó]gico\s+actual|"
            r"en\s+el\s+din[aá]mico\s+mundo\s+(?:actual|empresarial|de\s+hoy|laboral)|"
            r"en\s+el\s+mundo\s+actual|en\s+la\s+era\s+digital|en\s+la\s+era\s+actual|"
            r"en\s+los\s+tiempos\s+que\s+corren|en\s+el\s+panorama\s+actual)\s*[,:]?\s*",
            re.IGNORECASE,
        ),
    ),
]

# Sustituciones directas (clave en minúsculas -> reemplazo)
_REPLACEMENTS: dict[str, str] = {
    "juega un papel fundamental": "es decisivo",
    "juegan un papel fundamental": "son decisivos",
    "juega un papel clave": "es clave",
    "juegan un papel clave": "son clave",
    "juega un papel crucial": "es clave",
    "juegan un papel crucial": "son clave",
    "de cara al futuro": "a partir de ahora",
    "llevar al siguiente nivel": "mejorar",
    "lleva al siguiente nivel": "mejora",
    "llevar al máximo nivel": "mejorar",
    "aprovechar al máximo": "aprovechar",
    "aprovecha al máximo": "aprovecha",
    "aprovechando al máximo": "aprovechando",
    "dar un paso más allá": "avanzar",
    "da un paso más allá": "avanza",
    "un amplio abanico de": "varias",
    "un abanico de": "una variedad de",
    "una amplia gama de": "varias",
    "una gran variedad de": "varias",
    "por último pero no menos importante": "por último",
    "en última instancia": "al final",
    "a través de un enfoque integral y sólido": "con un método claro",
    "a través de un enfoque integral": "con un método claro",
    "constituye un factor determinante para asegurar": "asegura",
    "constituye un factor determinante para": "sirve para",
    "factor determinante": "clave",
    "ventaja competitiva sostenible": "ventaja real",
    "frente a los desafíos del mercado contemporáneo": "ante el mercado actual",
    "frente a los desafíos del": "ante los retos del",
    "mercado contemporáneo": "mercado actual",
    "paradigmas tradicionales": "métodos habituales",
    "sin precedentes": "inusual",
    "era digital": "actualidad",
    "de vanguardia": "avanzado",
    "soluciones innovadoras": "soluciones prácticas",
    "soluciones transformadoras": "soluciones prácticas",
    "transformadoras": "de gran impacto",
    "transformadores": "de gran impacto",
    "transformadora": "de gran impacto",
    "transformador": "de gran impacto",
    "revolucionarias": "novedosas",
    "revolucionarios": "novedosos",
    "revolucionaria": "novedosa",
    "revolucionario": "novedoso",
    "holísticas": "integrales",
    "holísticos": "integrales",
    "holística": "integral",
    "holístico": "integral",
    "paradigmas": "modelos",
    "paradigma": "modelo",
    "sinérgicas": "coordinadas",
    "sinérgicos": "coordinados",
    "sinérgica": "coordinada",
    "sinérgico": "coordinado",
    "sinergias": "colaboraciones",
    "sinergia": "colaboración",
    "potencializando": "impulsando",
    "potencializar": "impulsar",
    "potencializan": "impulsan",
    "potencializa": "impulsa",
    "potenciando": "impulsando",
    "potenciados": "impulsados",
    "potenciadas": "impulsadas",
    "potenciado": "impulsado",
    "potenciada": "impulsada",
    "potenciamos": "impulsamos",
    "potencian": "impulsan",
    "potenciar": "impulsar",
    "robustecimiento": "fortalecimiento",
    "robustecer": "fortalecer",
    "robustez": "solidez",
    "robustos": "sólidos",
    "robustas": "sólidas",
    "robusto": "sólido",
    "robusta": "sólida",
    "cruciales": "claves",
    "crucial": "clave",
}

_WORD_CHARS = "0-9A-Za-zÁÉÍÓÚÜÑáéíóúüñ"
_GERUND_SPLIT_RE = re.compile(
    r",\s+(?:y\s+)?(permitiendo|garantizando(?:\s+as[ií])?|optimizando|asegurando)\s+",
    re.IGNORECASE,
)
_GERUND_REWRITES: dict[str, str] = {
    "permitiendo": ". Esto permite ",
    "garantizando": ". Esto garantiza ",
    "optimizando": ". Esto optimiza ",
    "asegurando": ". Esto asegura ",
}
_REPLACEMENT_RE = re.compile(
    r"(?<![" + _WORD_CHARS + r"])(" + "|".join(re.escape(k) for k in sorted(_REPLACEMENTS, key=len, reverse=True)) + r")(?![" + _WORD_CHARS + r"])",
    re.IGNORECASE,
)

# Títulos genéricos -> títulos orientados a resultados
_TITLE_REWRITES: dict[str, str] = {
    "introduccion": "El punto de partida",
    "introduccion y contexto": "El punto de partida",
    "conclusion": "Qué hacemos ahora",
    "conclusiones": "Qué hacemos ahora",
    "resumen": "Tres ideas para recordar",
    "resumen ejecutivo": "Tres ideas para recordar",
    "resultados": "Resultados que importan",
    "resultados clave": "Resultados que importan",
    "objetivo": "Metas medibles",
    "objetivos": "Metas medibles",
    "estrategia": "Plan en tres movimientos",
    "contexto": "Dónde estamos",
    "situacion actual": "Dónde estamos",
    "gracias": "Hablemos de tu próximo paso",
    "preguntas": "Preguntas y siguientes pasos",
    "preguntas y respuestas": "Preguntas y siguientes pasos",
    "agenda": "Lo que vamos a ver",
    "indice": "Lo que vamos a ver",
    "metodologia": "Cómo lo hacemos",
    "presupuesto": "Qué cuesta y qué devuelve",
    "analisis": "Lo que dicen los datos",
    "beneficios": "Lo que ganas",
    "problema": "El reto real",
    "problematica": "El reto real",
    "conclusion final": "Qué hacemos ahora",
    "resumen y conclusiones": "Qué hacemos ahora",
}

_TRAILING_STOPWORDS = {
    "de", "del", "la", "el", "los", "las", "un", "una", "unos", "unas", "y", "o", "u", "e",
    "que", "en", "con", "sin", "por", "para", "al", "a", "su", "sus", "se", "lo", "como",
    "más", "mas", "pero", "entre", "desde", "hasta", "sobre", "este", "esta", "estos",
    "estas", "cada", "muy", "ya", "ni", "si", "sí", "no",
}

_BULLET_SPLIT_SEPARATORS = ("; ", ": ", " — ", " – ", ", ", " y ", " o ", " pero ", " porque ", " para ", " con ", " que ")


# ---------------------------------------------------------------------------
# Limpieza de texto
# ---------------------------------------------------------------------------


def _fold(text: str) -> str:
    norm = unicodedata.normalize("NFKD", text or "")
    return "".join(ch for ch in norm if not unicodedata.combining(ch)).lower()


def _capitalize_sentences(text: str) -> str:
    pattern = re.compile(r"(^|[.!?…]\s+|\n+)([¿¡\"'«(\[]*)([a-záéíóúüñ])")

    def repl(match: re.Match[str]) -> str:
        return match.group(1) + match.group(2) + match.group(3).upper()

    return pattern.sub(repl, text)


def _tidy_punctuation(text: str) -> str:
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r" +([,.;:!?])", r"\1", text)
    text = re.sub(r"(?: *, *){2,}", ", ", text)
    text = re.sub(r", *([.;:!?])", r"\1", text)
    text = re.sub(r"([.;:!?]){2,}", lambda m: m.group(0)[0] if m.group(0) not in ("...", "…") else m.group(0), text)
    text = re.sub(r"^[ ,;:]+", "", text)
    text = re.sub(r" {2,}", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def clean_text(text: str, changes: list[str] | None = None, where: str = "") -> str:
    """Limpia clichés de IA y normaliza puntuación y mayúsculas."""
    if text is None:
        return ""
    if not isinstance(text, str):
        text = str(text)
    original = text.replace("\u00a0", " ").replace("\u200b", "")
    if not original.strip():
        return ""
    text = re.sub(r"[ \t]+", " ", original)
    text = re.sub(r" *\n *", "\n", text).strip()

    for label, pattern in _FILLER_PATTERNS:
        def _remove(match: re.Match[str]) -> str:
            if changes is not None:
                snippet = match.group(0).strip(" ,:")
                if snippet:
                    changes.append(f"{where + ': ' if where else ''}{label} «{snippet}» eliminada")
            return ""

        text = pattern.sub(_remove, text)

    def _replace(match: re.Match[str]) -> str:
        word = match.group(0)
        replacement = _REPLACEMENTS[word.lower()]
        if changes is not None:
            changes.append(f"{where + ': ' if where else ''}«{word}» → «{replacement}»")
        if word.isupper() and len(word) > 1:
            return replacement.upper()
        if word[:1].isupper():
            return replacement[:1].upper() + replacement[1:]
        return replacement

    text = _REPLACEMENT_RE.sub(_replace, text)

    def _split_gerund(match: re.Match[str]) -> str:
        raw_gerund = match.group(1).lower().split()[0]
        rep = _GERUND_REWRITES.get(raw_gerund, ". Esto ")
        if changes is not None:
            changes.append(f"{where + ': ' if where else ''}oración dividida tras «{match.group(1)}»")
        return rep

    text = _GERUND_SPLIT_RE.sub(_split_gerund, text)
    text = _tidy_punctuation(text)
    text = _capitalize_sentences(text)
    return text.strip()


def find_banned(text: str) -> list[str]:
    """Devuelve las frases cliché presentes en un texto (para auditoría y tests)."""
    if not text:
        return []
    lowered = _fold(text)
    found: list[str] = []
    for phrase in BANNED_CANONICAL:
        needle = _fold(phrase)
        if " " in needle:
            if re.search(r"(?<![" + _WORD_CHARS + r"])" + re.escape(needle) + r"(?![" + _WORD_CHARS + r"])", lowered):
                found.append(phrase)
        else:
            if re.search(r"(?<![" + _WORD_CHARS + r"])" + re.escape(needle) + r"(?![" + _WORD_CHARS + r"])", lowered):
                found.append(phrase)
    return found


# ---------------------------------------------------------------------------
# Límites cognitivos: 1 idea por diapositiva, 3 bullets de 8 palabras
# ---------------------------------------------------------------------------


def _word_count(text: str) -> int:
    return len([w for w in re.split(r"\s+", text.strip()) if w])


def split_bullet(text: str, max_words: int = MAX_BULLET_WORDS) -> tuple[str, str | None]:
    """Devuelve (bullet corto <= 8 palabras, explicación larga o None).

    Si el bullet original ya cumple, se devuelve tal cual. Si no, se busca un
    corte natural (frase, puntuación, conector); en último caso se recorta y se
    eliminan palabras vacías finales. La explicación completa va a las notas.
    """
    text = (text or "").strip()
    if not text:
        return "", None
    words = text.split()
    if len(words) <= max_words:
        return text, None

    # 1) Primera frase completa si cabe
    m = re.match(r"^(.+?[.!?])\s+(.+)$", text)
    if m and _word_count(m.group(1)) <= max_words:
        short = m.group(1).rstrip(" .;:,")
        if short:
            return short, text

    # 2) Corte por puntuación fuerte o conector, buscando el trozo más largo que quepa
    best: str | None = None
    for sep in _BULLET_SPLIT_SEPARATORS:
        start = 0
        while True:
            idx = text.find(sep, start)
            if idx < 0:
                break
            left = text[:idx].strip(" ,;:—–")
            if left and _word_count(left) <= max_words and len(left.split()) >= 2:
                if best is None or len(left) > len(best):
                    best = left
            start = idx + 1
    if best:
        return best, text

    # 3) Recorte directo a 8 palabras, podando palabras vacías finales
    kept = words[:max_words]
    while len(kept) > 2 and kept[-1].strip(".,;:").lower() in _TRAILING_STOPWORDS:
        kept.pop()
    short = " ".join(kept).rstrip(" ,;:—–")
    if not short:
        return text, None
    return short, text


def _rewrite_title(title: str, changes: list[str], where: str) -> str:
    stripped = title.strip()
    key = _fold(stripped).strip(" .:!?¡¿\"'«»")
    replacement = _TITLE_REWRITES.get(key)
    if replacement and replacement.lower() != stripped.lower():
        changes.append(f"{where}: título reorientado «{stripped}» → «{replacement}»")
        return replacement
    return stripped


def _append_notes(notes: str, moved: list[str]) -> str:
    if not moved:
        return notes
    block = "Para desarrollar en voz alta:\n" + "\n".join(f"• {m}" for m in moved)
    notes = notes.strip()
    return f"{notes}\n\n{block}" if notes else block


def _limit_bullets(section: Section, changes: list[str], where: str) -> None:
    cleaned: list[str] = []
    seen: set[str] = set()
    for raw in section.bullets:
        bullet = clean_text(raw, changes, where)
        if not bullet:
            continue
        key = _fold(bullet).strip(" .")
        if key in seen:
            changes.append(f"{where}: bullet duplicado eliminado")
            continue
        seen.add(key)
        cleaned.append(bullet)

    kept: list[str] = []
    moved: list[str] = []
    for i, bullet in enumerate(cleaned):
        if i >= MAX_BULLETS:
            moved.append(bullet)
            changes.append(f"{where}: bullet {i + 1} movido a Notas del Orador (máximo {MAX_BULLETS})")
            continue
        short, overflow = split_bullet(bullet)
        if overflow is not None:
            moved.append(bullet)
            changes.append(f"{where}: bullet largo resumido a {_word_count(short)} palabras; explicación a Notas")
            kept.append(short)
        else:
            kept.append(short)
    section.bullets = kept
    if moved:
        section.notes = _append_notes(section.notes, moved)


def _clean_table(table: TableData | None, changes: list[str], where: str) -> None:
    if table is None:
        return
    table.caption = clean_text(table.caption, changes, f"{where} · tabla")
    table.headers = [clean_text(h, changes, f"{where} · tabla") or h for h in table.headers]
    for r, row in enumerate(table.rows):
        for c, cell in enumerate(row):
            if isinstance(cell, str) and cell:
                row[c] = clean_text(cell, changes, f"{where} · tabla")


def _clean_section(section: Section, changes: list[str], number: int) -> None:
    where = f"Sección {number}"
    section.title = clean_text(section.title, changes, where)
    if section.kind != "cover" and section.title:
        section.title = _rewrite_title(section.title, changes, where)
    section.subtitle = clean_text(section.subtitle, changes, where)
    section.body = clean_text(section.body, changes, where)
    section.callout = clean_text(section.callout, changes, where)
    section.notes = clean_text(section.notes, changes, where)
    section.image_caption = clean_text(section.image_caption, changes, where)
    _limit_bullets(section, changes, where)
    _clean_table(section.table, changes, where)
    for metric in section.metrics:
        metric["value"] = clean_text(metric.get("value", ""), changes, where)
        metric["label"] = clean_text(metric.get("label", ""), changes, where)
    if section.chart is not None:
        section.chart.title = clean_text(section.chart.title, changes, where)
        section.chart.categories = [clean_text(c, changes, where) or c for c in section.chart.categories]
        for s in section.chart.series:
            s["name"] = clean_text(str(s.get("name", "")), changes, where) or s.get("name", "")


def _clean_sheets(doc: DocumentModel, changes: list[str]) -> None:
    for s_idx, sheet in enumerate(doc.sheets, start=1):
        where = f"Hoja {s_idx}"
        sheet.title = clean_text(sheet.title, changes, where)
        sheet.subtitle = clean_text(sheet.subtitle, changes, where)
        new_headers: list[str] = []
        format_map: dict[str, str] = {}
        for c, header in enumerate(sheet.headers):
            cleaned = clean_text(header, changes, where) or header
            if cleaned in new_headers:
                cleaned = f"{cleaned} {c + 1}"
            new_headers.append(cleaned)
            old_fmt = sheet.column_formats.get(header, "text")
            format_map[cleaned] = old_fmt
        sheet.headers = new_headers
        sheet.column_formats = format_map
        for row in sheet.rows:
            for c, cell in enumerate(row):
                if not isinstance(cell, str) or not cell.strip():
                    continue
                stripped = cell.strip()
                if stripped.startswith("=") or stripped.startswith("%"):
                    continue
                if re.fullmatch(r"[-+]?[\d.,]+\s*%?", stripped):
                    continue
                row[c] = clean_text(cell, changes, f"{where} · celda")
        if sheet.chart is not None:
            sheet.chart.title = clean_text(sheet.chart.title, changes, where)
            for s in sheet.chart.series:
                s["name"] = clean_text(str(s.get("name", "")), changes, where) or s.get("name", "")


def apply_anti_ia(doc: DocumentModel) -> list[str]:
    """Aplica todas las reglas anti-IA al documento (in-place) y devuelve el registro."""
    changes: list[str] = []
    doc.title = clean_text(doc.title, changes, "Título del documento") or doc.title
    doc.subtitle = clean_text(doc.subtitle, changes, "Subtítulo")
    doc.client = clean_text(doc.client, changes, "Cliente")
    doc.author = clean_text(doc.author, changes, "Autor")
    doc.company = clean_text(doc.company, changes, "Empresa")

    for idx, section in enumerate(doc.sections, start=1):
        _clean_section(section, changes, idx)
    _clean_sheets(doc, changes)

    # Evitar duplicados exactos en el registro
    unique: list[str] = []
    for change in changes:
        if change not in unique:
            unique.append(change)
    doc.filter_log = unique
    return unique


def audit_document(doc: DocumentModel) -> list[str]:
    """Comprueba el cumplimiento de las reglas. Lista vacía = documento limpio."""
    problems: list[str] = []

    def check_text(label: str, text: str) -> None:
        for term in find_banned(text or ""):
            problems.append(f"{label}: contiene «{term}»")

    check_text("Título", doc.title)
    check_text("Subtítulo", doc.subtitle)
    for i, s in enumerate(doc.sections, start=1):
        check_text(f"Sección {i} · título", s.title)
        check_text(f"Sección {i} · subtítulo", s.subtitle)
        check_text(f"Sección {i} · párrafo", s.body)
        check_text(f"Sección {i} · llamada", s.callout)
        check_text(f"Sección {i} · notas", s.notes)
        if len(s.bullets) > MAX_BULLETS:
            problems.append(f"Sección {i}: {len(s.bullets)} bullets (máximo {MAX_BULLETS})")
        for b in s.bullets:
            check_text(f"Sección {i} · bullet", b)
            if _word_count(b) > MAX_BULLET_WORDS:
                problems.append(f"Sección {i}: bullet con {_word_count(b)} palabras «{b}»")
        if s.table:
            for h in s.table.headers:
                check_text(f"Sección {i} · tabla", h)
            for row in s.table.rows:
                for cell in row:
                    check_text(f"Sección {i} · tabla", cell)
    for i, sheet in enumerate(doc.sheets, start=1):
        check_text(f"Hoja {i} · título", sheet.title)
        check_text(f"Hoja {i} · subtítulo", sheet.subtitle)
        for row in sheet.rows:
            for cell in row:
                if isinstance(cell, str) and not cell.strip().startswith("="):
                    check_text(f"Hoja {i} · celda", cell)
    return problems


def summarize_changes(changes: Iterable[str]) -> str:
    """Resumen corto para la interfaz."""
    items = list(changes)
    if not items:
        return "Sin cambios: el texto ya cumplía las reglas."
    return f"{len(items)} ajuste{'s' if len(items) != 1 else ''} aplicado{'s' if len(items) != 1 else ''}"


def _extract_candidate_points(text: str) -> list[str]:
    """Divide un texto libre en puntos o frases independientes."""
    points: list[str] = []
    for raw_line in text.splitlines():
        line = re.sub(r"^\s*(?:[-•*]|\d+[.)])\s*", "", raw_line).strip()
        if not line:
            continue
        sentences = [s.strip() for s in re.split(r"(?<=[.!?])\s+", line) if s.strip()]
        points.extend(sentences if len(sentences) > 1 else [line])
    return points


# ---------------------------------------------------------------------------
# Detector estilométrico y limpieza de narrativa/cuentos generados por IA
# ---------------------------------------------------------------------------

NARRATIVE_AI_PHRASES: tuple[str, ...] = (
    "había una vez",
    "érase una vez",
    "en un pequeño pueblo",
    "en un rincón olvidado",
    "en un lejano reino",
    "en un mundo donde",
    "en el corazón de",
    "bajo un cielo estrellado",
    "bajo la luz de la luna",
    "al caer la noche",
    "con el paso del tiempo",
    "desde aquel día",
    "y así fue como",
    "y colorín colorado",
    "sin dudarlo",
    "sin pensarlo dos veces",
    "en lo más profundo",
    "el verdadero significado",
    "una valiosa lección",
    "aprendió una lección",
    "sus ojos brillaron",
    "con una sonrisa en el rostro",
    "llenó de asombro",
    "llenó de esperanza",
    "corazón latía con fuerza",
    "brillaba con luz propia",
    "como nunca antes",
    "más allá de lo imaginable",
    "giro inesperado",
    "un sentimiento de",
    "una sensación de",
    "nunca olvidaría",
    "susurraba",
    "susurró",
    "susurros",
    "resplandor",
    "centelleaba",
    "enigmático",
    "enigmática",
    "misterioso",
    "misteriosa",
    "fascinante",
    "extraordinario",
    "extraordinaria",
    "inolvidable",
    "tapiz",
    "sinfonía",
    "torbellino",
    "moraleja",
)

_NARRATIVE_FILLERS: list[tuple[str, re.Pattern[str]]] = [
    (
        "apertura de cuento IA",
        re.compile(
            r"^\s*(?:hab[ií]a\s+una\s+vez|[eé]rase\s+una\s+vez)\s*[,:]?\s*",
            re.IGNORECASE | re.MULTILINE,
        ),
    ),
    (
        "fórmula de cierre IA",
        re.compile(
            r"(?:,\s*)?\b(?:y\s+color[ií]n\s+colorado[^.!?\n]*|y\s+as[ií]\s+fue\s+como\s+|"
            r"moraleja\s*:\s*)",
            re.IGNORECASE,
        ),
    ),
]

_NARRATIVE_REPLACEMENTS: dict[str, str] = {
    "en un pequeño pueblo": "en un pueblo",
    "en un rincón olvidado": "en un lugar apartado",
    "en el corazón de": "en el centro de",
    "bajo un cielo estrellado": "de noche",
    "bajo la luz de la luna": "a la luz de la luna",
    "al caer la noche": "al anochecer",
    "con el paso del tiempo": "con los años",
    "desde aquel día": "desde entonces",
    "sin dudarlo": "enseguida",
    "sin pensarlo dos veces": "al instante",
    "en lo más profundo de": "dentro de",
    "en lo más profundo": "muy adentro",
    "sus ojos brillaron": "se alegró",
    "con una sonrisa en el rostro": "sonriendo",
    "llenó de asombro": "sorprendió",
    "llenó de esperanza": "animó",
    "corazón latía con fuerza": "estaba nervioso",
    "brillaba con luz propia": "destacaba",
    "como nunca antes": "mucho más",
    "más allá de lo imaginable": "enormemente",
    "giro inesperado": "cambio brusco",
    "un sentimiento de": "algo de",
    "una sensación de": "algo de",
    "el verdadero significado": "el sentido",
    "una valiosa lección": "algo útil",
    "susurraba": "decía en voz baja",
    "susurró": "dijo en voz baja",
    "susurros": "murmullos",
    "resplandor": "brillo",
    "centelleaba": "brillaba",
    "enigmático": "extraño",
    "enigmática": "extraña",
    "misterioso": "raro",
    "misteriosa": "rara",
    "fascinante": "llamativo",
    "extraordinario": "notable",
    "extraordinaria": "notable",
    "inolvidable": "memorable",
}

_NARRATIVE_REPLACEMENT_RE = re.compile(
    r"(?<![" + _WORD_CHARS + r"])("
    + "|".join(re.escape(k) for k in sorted(_NARRATIVE_REPLACEMENTS, key=len, reverse=True))
    + r")(?!(?:[" + _WORD_CHARS + r"]))",
    re.IGNORECASE,
)

_TEMPLATE_CONNECTORS: tuple[str, ...] = (
    "sin embargo",
    "no obstante",
    "además",
    "por lo tanto",
    "asimismo",
    "mientras tanto",
    "de repente",
    "finalmente",
    "a pesar de",
    "a medida que",
    "por otro lado",
    "en cambio",
)


def find_ai_phrases(text: str) -> list[str]:
    """Detecta clichés corporativos y expresiones típicas de relatos/textos de IA."""
    found = find_banned(text)
    if not text:
        return found
    lowered = _fold(text)
    for phrase in NARRATIVE_AI_PHRASES:
        needle = _fold(phrase)
        if re.search(r"(?<![" + _WORD_CHARS + r"])" + re.escape(needle) + r"(?![" + _WORD_CHARS + r"])", lowered):
            if phrase not in found:
                found.append(phrase)
    return found


_HEAVY_AI_PHRASES: set[str] = {
    "en el dinámico entorno",
    "entorno tecnológico actual",
    "es fundamental destacar",
    "cabe señalar que",
    "resulta imperativo subrayar",
    "a través de un enfoque integral",
    "sin precedentes",
    "por otro lado",
    "en última instancia",
    "paradigmas tradicionales",
    "ventaja competitiva sostenible",
    "frente a los desafíos del",
    "mercado contemporáneo",
    "en conclusión",
    "factor determinante",
    "era digital",
    "en el dinámico mundo actual",
    "en el dinámico mundo",
    "cabe destacar",
    "es importante destacar",
}

_TRAILING_GERUND_RE = re.compile(
    r",\s+(?:y\s+)?(?:permitiendo|garantizando(?:\s+as[ií])?|optimizando|asegurando)\b",
    re.IGNORECASE,
)


def analyze_ai_signals(text: str) -> dict[str, Any]:
    """Calcula un índice heurístico (0-100%) de señales típicas de texto generado por IA."""
    raw = (text or "").strip()
    if not raw:
        return {"score": 0, "level": "Bajo", "detected_cliches": [], "reasons": []}

    words = [w for w in re.split(r"\s+", raw) if w]
    n_words = max(1, len(words))
    lowered = _fold(raw)
    cliches = find_ai_phrases(raw)

    # Base natural para texto limpio y variado (10% - 22%)
    score = 14
    reasons: list[str] = []

    # 1) Clichés corporativos y narrativos de IA (sin techo artificial)
    if cliches:
        pts = sum(15 if c in _HEAVY_AI_PHRASES else 12 for c in cliches)
        score += pts
        sample = ", ".join(cliches[:4]) + ("…" if len(cliches) > 4 else "")
        reasons.append(f"{len(cliches)} expresión(es) típica(s) de IA: {sample}")

    # 2) Gerundios encadenados al final de frase (+8% cada uno)
    gerund_hits = len(_TRAILING_GERUND_RE.findall(raw))
    if gerund_hits:
        score += gerund_hits * 8
        reasons.append(f"Gerundios encadenados al final de frase ({gerund_hits})")

    # 3) Exceso de adverbios en -mente
    mente = re.findall(r"\b[a-záéíóúüñ]{4,}mente\b", raw, re.IGNORECASE)
    mente_ratio = len(mente) / n_words
    if len(mente) >= 3 or (n_words >= 30 and mente_ratio >= 0.03):
        score += min(20, 8 + len(mente) * 3)
        reasons.append(f"Exceso de adverbios en -mente ({len(mente)})")

    # 4) Densidad de conectores de molde
    conn_hits = 0
    for conn in _TEMPLATE_CONNECTORS:
        conn_hits += len(re.findall(r"\b" + re.escape(_fold(conn)) + r"\b", lowered))
    if conn_hits >= 3 or (n_words >= 35 and conn_hits / n_words >= 0.03):
        score += min(18, 6 + conn_hits * 3)
        reasons.append(f"Alta densidad de conectores de molde ({conn_hits})")

    # 5) Uniformidad de longitud de oraciones (+15% a +25% si baja variación y sin frases cortas)
    sentences = [s.strip() for s in re.split(r"[.!?]+", raw) if len(s.strip().split()) >= 3]
    if len(sentences) >= 3:
        lengths = [len(s.split()) for s in sentences]
        mean = sum(lengths) / len(lengths)
        has_short = any(l < 10 for l in lengths)
        if mean >= 16:
            variance = sum((x - mean) ** 2 for x in lengths) / len(lengths)
            std = variance ** 0.5
            cv = std / mean
            if not has_short and cv < 0.35:
                score += 22
                reasons.append("Ritmo muy uniforme en oraciones largas sin frases cortas (< 10 palabras)")
            elif not has_short and cv < 0.48:
                score += 15
                reasons.append("Oraciones largas uniformes sin pausas breves")
        elif mean >= 14 and len(sentences) >= 4:
            variance = sum((x - mean) ** 2 for x in lengths) / len(lengths)
            std = variance ** 0.5
            if std / mean < 0.30 and not has_short:
                score += 15
                reasons.append("Ritmo uniforme entre oraciones")

    # 6) Guiones largos (—) frecuentes
    em_dashes = raw.count("—")
    if em_dashes >= 2:
        score += min(15, em_dashes * 5)
        reasons.append(f"Uso frecuente de guiones largos «—» ({em_dashes})")

    score = max(0, min(100, score))
    level = "Alto" if score >= 55 else ("Medio" if score >= 25 else "Bajo")
    return {
        "score": score,
        "level": level,
        "detected_cliches": cliches,
        "reasons": reasons,
    }


def clean_ai_prose(text: str, changes: list[str] | None = None) -> str:
    """Limpia clichés corporativos y también muletillas/tópicos narrativos de IA."""
    cleaned = clean_text(text, changes)
    if not cleaned:
        return ""
    for label, pattern in _NARRATIVE_FILLERS:
        def _rem(match: re.Match[str]) -> str:
            if changes is not None:
                snippet = match.group(0).strip(" ,:")
                if snippet:
                    changes.append(f"{label} «{snippet}» eliminada")
            return ""
        cleaned = pattern.sub(_rem, cleaned)

    def _rep_narr(match: re.Match[str]) -> str:
        word = match.group(0)
        rep = _NARRATIVE_REPLACEMENTS[word.lower()]
        if changes is not None:
            changes.append(f"«{word}» → «{rep}»")
        if word[:1].isupper():
            return rep[:1].upper() + rep[1:]
        return rep

    cleaned = _NARRATIVE_REPLACEMENT_RE.sub(_rep_narr, cleaned)
    cleaned = _tidy_punctuation(cleaned)
    cleaned = _capitalize_sentences(cleaned)
    return cleaned.strip()


def process_free_text(text: str, mode: str = "clean", title_hint: str = "") -> dict[str, Any]:
    """Procesa texto libre con el filtro Anti-IA sin necesidad de un DocumentModel.

    Modos soportados:
    - "clean": limpieza directa conservando párrafos y estructura.
    - "executive": condensa en máx. 3 viñetas de <= 8 palabras + notas detalladas.
    - "summary": título orientado a resultados + resumen ejecutivo + notas.
    """
    raw = (text or "").replace("\r\n", "\n").strip()
    signals_before = analyze_ai_signals(raw)
    detected_cliches = list(signals_before["detected_cliches"])
    stats_before = {"words": _word_count(raw), "chars": len(raw)}
    changes: list[str] = []

    if not raw:
        return {
            "cleaned_text": "",
            "title": clean_text(title_hint, changes) if title_hint else "",
            "bullets": [],
            "notes": "",
            "changes": [],
            "detected_cliches": [],
            "remaining_issues": [],
            "signals_before": signals_before,
            "signals_after": signals_before,
            "stats_before": stats_before,
            "stats_after": {"words": 0, "chars": 0},
        }

    paragraphs = [p.strip() for p in re.split(r"\n\s*\n", raw) if p.strip()]
    cleaned_paragraphs = [clean_ai_prose(p, changes) for p in paragraphs]
    cleaned_paragraphs = [p for p in cleaned_paragraphs if p]
    full_clean = "\n\n".join(cleaned_paragraphs)

    raw_title = title_hint.strip()
    if not raw_title and cleaned_paragraphs:
        first_line = cleaned_paragraphs[0].splitlines()[0].strip()
        first_sentence = re.split(r"(?<=[.!?])\s+", first_line)[0].rstrip(" .:")
        if _word_count(first_sentence) <= 10:
            raw_title = first_sentence
        else:
            raw_title = " ".join(first_sentence.split()[:7]).rstrip(" ,;:")
    title = _rewrite_title(clean_ai_prose(raw_title, changes), changes, "Título") if raw_title else ""

    bullets: list[str] = []
    notes = ""

    if mode == "executive":
        candidates = _extract_candidate_points(full_clean)
        seen: set[str] = set()
        overflow_notes: list[str] = []
        for idx, pt in enumerate(candidates):
            key = _fold(pt).strip(" .")
            if not key or key in seen:
                continue
            seen.add(key)
            if len(bullets) >= MAX_BULLETS:
                overflow_notes.append(pt)
                changes.append(f"Punto {idx + 1} movido a Notas (máximo {MAX_BULLETS} viñetas)")
                continue
            short, overflow = split_bullet(pt)
            bullets.append(short)
            if overflow is not None:
                overflow_notes.append(pt)
                changes.append(f"Viñeta resumida a {_word_count(short)} palabras; detalle a Notas")
        notes = "\n".join(f"• {n}" for n in overflow_notes)
        cleaned_text = "\n".join(f"• {b}" for b in bullets)
    elif mode == "summary":
        candidates = _extract_candidate_points(full_clean)
        kept: list[str] = []
        rest: list[str] = []
        words_so_far = 0
        for pt in candidates:
            wc = _word_count(pt)
            if not kept or (len(kept) < 3 and words_so_far + wc <= 65):
                kept.append(pt if pt.endswith((".", "!", "?")) else f"{pt}.")
                words_so_far += wc
            else:
                rest.append(pt)
        cleaned_text = " ".join(kept)
        if rest:
            notes = "\n".join(f"• {r}" for r in rest)
            changes.append(f"{len(rest)} frase(s) adicional(es) movida(s) a Notas")
    else:
        cleaned_text = full_clean

    unique_changes: list[str] = []
    for ch in changes:
        if ch not in unique_changes:
            unique_changes.append(ch)

    signals_after = analyze_ai_signals(cleaned_text)
    remaining = list(signals_after["detected_cliches"])
    stats_after = {"words": _word_count(cleaned_text), "chars": len(cleaned_text)}
    return {
        "cleaned_text": cleaned_text,
        "title": title,
        "bullets": bullets,
        "notes": notes,
        "changes": unique_changes,
        "detected_cliches": detected_cliches,
        "remaining_issues": remaining,
        "signals_before": signals_before,
        "signals_after": signals_after,
        "stats_before": stats_before,
        "stats_after": stats_after,
    }
