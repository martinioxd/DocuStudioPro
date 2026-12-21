"""Procesador universal 100% local para texto libre, Markdown, JSON y archivos locales.

Convierte cualquier entrada del usuario en un `DocumentModel` estructurado
sin llamadas de red ni relleno artificial.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from core.models import Brief, DocumentModel, Section, SheetModel, TableData


class InputParseError(Exception):
    """Error controlado al leer o interpretar la entrada del usuario."""


def detect_input_format(raw_text: str) -> str:
    """Detecta automáticamente si la entrada es 'json', 'markdown' o 'text'."""
    text = (raw_text or "").strip()
    if not text:
        return "text"
    if text.startswith("{") and text.endswith("}"):
        try:
            parsed = json.loads(text)
            if isinstance(parsed, dict):
                return "json"
        except json.JSONDecodeError:
            pass
    md_patterns = (
        r"(?m)^#{1,3}\s+\S",
        r"(?m)^```",
        r"(?m)^\|.+\|\s*$",
        r"(?m)^[-*]\s+\S",
        r"(?m)^>\s+\S",
    )
    if any(re.search(pat, text) for pat in md_patterns):
        return "markdown"
    return "text"


def extract_text_from_file(file_path: str | Path) -> str:
    """Extrae texto localmente desde .md, .txt, .json, .docx o .pdf."""
    path = Path(str(file_path))
    if not path.exists():
        raise InputParseError(f"El archivo no existe: {path.name}")
    ext = path.suffix.lower()

    if ext in (".md", ".txt", ".json"):
        for encoding in ("utf-8-sig", "utf-8", "latin-1"):
            try:
                return path.read_text(encoding=encoding)
            except UnicodeDecodeError:
                continue
        raise InputParseError(f"No se pudo decodificar el archivo de texto: {path.name}")

    if ext == ".docx":
        try:
            from docx import Document as DocxDocument

            doc = DocxDocument(str(path))
            parts: list[str] = []
            for p in doc.paragraphs:
                txt = (p.text or "").strip()
                if not txt:
                    continue
                style_name = (p.style.name or "").lower() if p.style else ""
                if "heading 1" in style_name or "título 1" in style_name or style_name == "title":
                    parts.append(f"# {txt}")
                elif "heading 2" in style_name or "título 2" in style_name:
                    parts.append(f"## {txt}")
                elif "heading 3" in style_name or "título 3" in style_name:
                    parts.append(f"### {txt}")
                else:
                    parts.append(txt)
            for tbl in doc.tables:
                rows = [[(c.text or "").strip().replace("\n", " ") for c in r.cells] for r in tbl.rows]
                if rows and rows[0]:
                    parts.append("")
                    parts.append("| " + " | ".join(rows[0]) + " |")
                    parts.append("| " + " | ".join(["---"] * len(rows[0])) + " |")
                    for r in rows[1:]:
                        parts.append("| " + " | ".join(r) + " |")
            return "\n\n".join(parts).strip()
        except Exception as exc:
            raise InputParseError(f"No se pudo leer el archivo DOCX ({path.name}): {exc}") from exc

    if ext == ".pdf":
        try:
            try:
                import pymupdf as fitz  # type: ignore
            except Exception:  # pragma: no cover
                import fitz  # type: ignore

            chunks: list[str] = []
            with fitz.open(str(path)) as pdf:
                for page in pdf:
                    txt = (page.get_text("text") or "").strip()
                    if txt:
                        chunks.append(txt)
            return "\n\n".join(chunks).strip()
        except Exception as exc:
            raise InputParseError(f"No se pudo leer el archivo PDF ({path.name}): {exc}") from exc

    raise InputParseError(f"Formato no soportado ({ext}). Usa .md, .txt, .json, .docx o .pdf.")


def _apply_brief_defaults(doc: DocumentModel, brief: Brief) -> DocumentModel:
    if not doc.title or doc.title == "Documento sin título":
        doc.title = brief.title or brief.topic or "Documento sin título"
    if not doc.author and brief.author:
        doc.author = brief.author
    if not doc.company and brief.company:
        doc.company = brief.company
    if not doc.client and brief.client:
        doc.client = brief.client
    if brief.palette:
        doc.palette = brief.palette
    if brief.tone:
        doc.tone = brief.tone
    if brief.focus:
        doc.focus = brief.focus
    doc.provider = "manual"
    return doc.normalized()


def _parse_json_document(raw_text: str, brief: Brief) -> DocumentModel:
    try:
        data = json.loads(raw_text.strip())
    except json.JSONDecodeError as exc:
        raise InputParseError(f"El JSON pegado tiene un error de sintaxis: {exc}") from exc
    if not isinstance(data, dict):
        raise InputParseError("El JSON debe ser un objeto con 'title' y 'sections'.")
    doc = DocumentModel.from_dict(data)
    return _apply_brief_defaults(doc, brief)


def _is_table_separator(line: str) -> bool:
    stripped = line.strip().strip("|").strip()
    if not stripped:
        return False
    return all(re.fullmatch(r":?-{2,}:?", cell.strip()) for cell in stripped.split("|"))


def _split_table_row(line: str) -> list[str]:
    inner = line.strip()
    if inner.startswith("|"):
        inner = inner[1:]
    if inner.endswith("|"):
        inner = inner[:-1]
    return [c.strip() for c in inner.split("|")]


def _parse_markdown_document(raw_text: str, brief: Brief) -> DocumentModel:
    lines = raw_text.replace("\r\n", "\n").split("\n")
    doc_title = brief.title.strip() or ""
    doc_subtitle = ""
    sections: list[Section] = []

    cur_title = ""
    cur_body_lines: list[str] = []
    cur_bullets: list[str] = []
    cur_callout_lines: list[str] = []
    cur_code_lines: list[str] = []
    cur_code_lang = ""
    cur_table_lines: list[str] = []

    in_code = False

    def _flush_section() -> None:
        nonlocal cur_title, cur_body_lines, cur_bullets, cur_callout_lines, cur_code_lines, cur_code_lang, cur_table_lines
        has_content = any([
            cur_title.strip(),
            cur_body_lines,
            cur_bullets,
            cur_callout_lines,
            cur_code_lines,
            cur_table_lines,
        ])
        if not has_content:
            return
        table: TableData | None = None
        if cur_table_lines:
            parsed_rows = [_split_table_row(r) for r in cur_table_lines if not _is_table_separator(r)]
            if parsed_rows:
                table = TableData(headers=parsed_rows[0], rows=parsed_rows[1:]).normalized()
                if table.is_empty():
                    table = None

        kind = "content"
        if table is not None and not cur_body_lines and not cur_bullets:
            kind = "table"
        elif cur_callout_lines and not cur_body_lines and not cur_bullets and not cur_code_lines:
            kind = "quote"

        sections.append(
            Section(
                kind=kind,
                title=cur_title.strip() or f"Sección {len(sections) + 1}",
                body="\n".join(cur_body_lines).strip(),
                bullets=list(cur_bullets),
                callout=" ".join(cur_callout_lines).strip(),
                code="\n".join(cur_code_lines).rstrip(),
                code_lang=cur_code_lang.strip(),
                table=table,
            ).normalized()
        )
        cur_title = ""
        cur_body_lines = []
        cur_bullets = []
        cur_callout_lines = []
        cur_code_lines = []
        cur_code_lang = ""
        cur_table_lines = []

    for line in lines:
        stripped = line.strip()

        if in_code:
            if stripped.startswith("```"):
                in_code = False
            else:
                cur_code_lines.append(line.rstrip())
            continue

        if stripped.startswith("```"):
            in_code = True
            cur_code_lang = stripped[3:].strip().lower()
            continue

        if stripped.startswith("# ") and not doc_title:
            doc_title = stripped[2:].strip()
            continue

        if stripped.startswith("## ") or (stripped.startswith("# ") and doc_title):
            _flush_section()
            cur_title = stripped.lstrip("#").strip()
            continue

        if stripped.startswith("### "):
            sub = stripped[4:].strip()
            if cur_title:
                cur_body_lines.append(f"**{sub}**")
            else:
                cur_title = sub
            continue

        if stripped.startswith("|") and "|" in stripped[1:]:
            cur_table_lines.append(stripped)
            continue

        if stripped.startswith("> "):
            cur_callout_lines.append(stripped[2:].strip())
            continue

        bullet_match = re.match(r"^(?:[-*]|\d+[.)])\s+(.+)$", stripped)
        if bullet_match:
            cur_bullets.append(bullet_match.group(1).strip())
            continue

        if stripped:
            cur_body_lines.append(stripped)
        elif cur_body_lines and cur_body_lines[-1] != "":
            cur_body_lines.append("")

    _flush_section()

    if not doc_title:
        doc_title = brief.topic.strip() or (sections[0].title if sections else "Documento")

    doc = DocumentModel(
        title=doc_title,
        subtitle=doc_subtitle,
        sections=sections,
    )
    return _apply_brief_defaults(doc, brief)


def _parse_free_text_document(raw_text: str, brief: Brief) -> DocumentModel:
    text = (raw_text or "").replace("\r\n", "\n").strip()
    if not text:
        raise InputParseError("Escribe o pega contenido antes de generar el documento.")

    paragraphs = [p.strip() for p in re.split(r"\n\s*\n", text) if p.strip()]
    doc_title = brief.title.strip() or brief.topic.strip()

    if not doc_title:
        first_lines = paragraphs[0].splitlines()
        if len(first_lines) == 1 and len(first_lines[0]) <= 80 and not first_lines[0].endswith("."):
            doc_title = first_lines[0]
            paragraphs = paragraphs[1:]
        else:
            words = paragraphs[0].split()
            doc_title = " ".join(words[:7]) + ("…" if len(words) > 7 else "")

    sections: list[Section] = []
    for idx, para in enumerate(paragraphs, start=1):
        lines = [ln.strip() for ln in para.splitlines() if ln.strip()]
        if not lines:
            continue
        title = ""
        body_lines = lines
        if len(lines) > 1 and len(lines[0]) <= 70 and not lines[0].endswith("."):
            title = lines[0]
            body_lines = lines[1:]
        else:
            first_sentence = re.split(r"(?<=[.!?])\s+", lines[0], maxsplit=1)[0]
            words = first_sentence.rstrip(".!?").split()
            title = " ".join(words[:6]) if words else f"Sección {idx}"

        sections.append(
            Section(
                kind="content",
                title=title,
                body="\n".join(body_lines).strip(),
            ).normalized()
        )

    if not sections:
        sections.append(Section(kind="content", title=doc_title, body=text).normalized())

    doc = DocumentModel(title=doc_title, sections=sections)
    return _apply_brief_defaults(doc, brief)


def parse_universal_input(raw_text: str, brief: Brief | None = None) -> DocumentModel:
    """Convierte texto libre, Markdown o JSON en un `DocumentModel` 100% local."""
    active_brief = (brief or Brief()).normalized()
    fmt = detect_input_format(raw_text)
    if fmt == "json":
        return _parse_json_document(raw_text, active_brief)
    if fmt == "markdown":
        return _parse_markdown_document(raw_text, active_brief)
    return _parse_free_text_document(raw_text, active_brief)
