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
from typing import Iterable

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
            r"para\s+finalizar|en\s+definitiva|resumiendo)\s*[,:]?\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "muletilla de énfasis",
        re.compile(
            r"(?:,\s*)?\b(?:cabe\s+destacar(?:\s+que)?|es\s+importante\s+destacar(?:\s+que)?|"
            r"es\s+crucial\s+destacar(?:\s+que)?|es\s+necesario\s+destacar(?:\s+que)?|"
            r"conviene\s+destacar(?:\s+que)?|conviene\s+se[ñn]alar(?:\s+que)?|"
            r"no\s+cabe\s+duda(?:\s+de)?\s+que|sin\s+lugar\s+a\s+dudas\s*,?|"
            r"sin\s+duda\s+alguna\s*,?)\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "muletilla de época",
        re.compile(
            r"(?:,\s*)?\b(?:en\s+el\s+din[aá]mico\s+mundo\s+(?:actual|empresarial|de\s+hoy|laboral)|"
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
