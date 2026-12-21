"""Modelo de datos único para DocuStudio Pro.

Un `DocumentModel` contiene dos partes complementarias:
- `sections`: narrativa (diapositivas del .pptx y secciones del .docx/.pdf).
- `sheets`: datos (hojas del libro .xlsx), con celdas que pueden ser fórmulas.

Cualquier proyecto puede exportarse a los cuatro formatos; los builders
degradan con elegancia cuando falta una de las partes.
"""

from __future__ import annotations

import re
import unicodedata
import uuid
from dataclasses import dataclass, field
from typing import Any

# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------

SECTION_KINDS = ("cover", "content", "metrics", "table", "chart", "quote", "closing")
SECTION_LAYOUTS = (
    "auto",
    "bullets",
    "image_right",
    "image_full",
    "metrics",
    "table",
    "chart",
    "quote",
)
SHEET_FORMATS = ("text", "number", "currency", "percent", "integer")
CHART_TYPES = ("bar", "line", "pie", "doughnut")
TONES = ("simple", "ejecutivo", "natural", "persuasivo")
FOCUS_OPTIONS = ("presentation", "report", "spreadsheet", "pack")


def new_id(prefix: str = "id") -> str:
    return f"{prefix}_{uuid.uuid4().hex[:10]}"


def _text(value: Any, default: str = "") -> str:
    if value is None:
        return default
    if isinstance(value, str):
        return value
    if isinstance(value, bool):
        return "Sí" if value else "No"
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value).replace(".", ",")
    return str(value)


def _num(value: Any, default: float = 0.0) -> float:
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        raw = value.strip().replace("€", "").replace("$", "").replace(" ", "")
        if raw.endswith("%"):
            raw = raw[:-1]
        if "," in raw and "." in raw:
            raw = raw.replace(".", "").replace(",", ".")
        elif "," in raw:
            raw = raw.replace(",", ".")
        try:
            return float(raw)
        except ValueError:
            return default
    return default


def _clean_cell_string(value: Any) -> str:
    """Convierte una celda a texto estable (sin '49.0' ni notación rara)."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "VERDADERO" if value else "FALSO"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer() and abs(value) < 1e15:
            return str(int(value))
        return ("%.6f" % value).rstrip("0").rstrip(".")
    return str(value)


def slugify_filename(text: str, fallback: str = "documento", max_len: int = 60) -> str:
    """Nombre de archivo seguro para Windows, sin acentos ni caracteres raros."""
    base = unicodedata.normalize("NFKD", text or "")
    base = "".join(ch for ch in base if not unicodedata.combining(ch))
    base = re.sub(r"[^A-Za-z0-9 _-]+", " ", base)
    base = re.sub(r"\s+", "_", base).strip("_-.")
    base = re.sub(r"_+", "_", base)
    return (base[:max_len].strip("_-") or fallback)


# ---------------------------------------------------------------------------
# Piezas de contenido
# ---------------------------------------------------------------------------


@dataclass
class TableData:
    headers: list[str] = field(default_factory=list)
    rows: list[list[str]] = field(default_factory=list)
    caption: str = ""

    def normalized(self) -> "TableData":
        headers = [_text(h).strip() for h in (self.headers or [])]
        rows: list[list[str]] = []
        for row in self.rows or []:
            if isinstance(row, (list, tuple)):
                rows.append([_text(c).strip() for c in row])
            elif row is None:
                rows.append([])
            else:
                rows.append([_text(row).strip()])
        width = max([len(headers)] + [len(r) for r in rows] + [0])
        if width == 0:
            return TableData()
        while len(headers) < width:
            headers.append(f"Columna {len(headers) + 1}")
        for i, h in enumerate(headers):
            if not h:
                headers[i] = f"Columna {i + 1}"
        # Quitar columnas totalmente vacías al final
        while width > 0 and all(len(r) <= width - 1 or not r[width - 1] for r in rows) and width > len(headers):
            width -= 1
        for r in rows:
            if len(r) < width:
                r.extend([""] * (width - len(r)))
            elif len(r) > width:
                del r[width:]
        headers = headers[:width]
        # Eliminar filas completamente vacías
        rows = [r for r in rows if any(c.strip() for c in r)]
        return TableData(headers=headers, rows=rows, caption=_text(self.caption).strip())

    def is_empty(self) -> bool:
        return not self.headers and not self.rows

    def to_dict(self) -> dict[str, Any]:
        return {"headers": list(self.headers), "rows": [list(r) for r in self.rows], "caption": self.caption}

    @classmethod
    def from_dict(cls, data: Any) -> "TableData | None":
        if not data or not isinstance(data, dict):
            return None
        table = cls(
            headers=[_text(h) for h in (data.get("headers") or [])],
            rows=[
                [_text(c) for c in row] if isinstance(row, (list, tuple)) else [_text(row)]
                for row in (data.get("rows") or [])
            ],
            caption=_text(data.get("caption")),
        ).normalized()
        return None if table.is_empty() else table


@dataclass
class ChartSpec:
    chart_type: str = "bar"
    title: str = ""
    categories: list[str] = field(default_factory=list)
    series: list[dict[str, Any]] = field(default_factory=list)  # [{"name": str, "values": [float, ...]}]
    stacked: bool = False
    # Referencias por índice de columna cuando el gráfico vive en una hoja Excel
    category_col: int | None = None
    series_cols: list[int] = field(default_factory=list)

    def normalized(self) -> "ChartSpec":
        ctype = _text(self.chart_type).lower().strip()
        if ctype not in CHART_TYPES:
            ctype = "bar"
        series: list[dict[str, Any]] = []
        for s in self.series or []:
            if not isinstance(s, dict):
                continue
            values = s.get("values") or []
            if not isinstance(values, (list, tuple)):
                values = [values]
            clean_values = [_num(v) for v in values]
            series.append({"name": _text(s.get("name")) or f"Serie {len(series) + 1}", "values": clean_values})
        length = max([len(self.categories or [])] + [len(s["values"]) for s in series] + [0])
        categories = [_text(c) for c in (self.categories or [])]
        if len(categories) < length:
            categories += [str(i + 1) for i in range(len(categories), length)]
        categories = categories[:length]
        for s in series:
            if len(s["values"]) < length:
                s["values"] += [0.0] * (length - len(s["values"]))
            s["values"] = s["values"][:length]
        category_col = self.category_col
        try:
            category_col = int(category_col) if category_col is not None else None
        except (TypeError, ValueError):
            category_col = None
        series_cols: list[int] = []
        for c in self.series_cols or []:
            try:
                idx = int(c)
                if idx not in series_cols:
                    series_cols.append(idx)
            except (TypeError, ValueError):
                continue
        return ChartSpec(
            chart_type=ctype,
            title=_text(self.title).strip(),
            categories=categories,
            series=series,
            stacked=bool(self.stacked),
            category_col=category_col,
            series_cols=series_cols,
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "chart_type": self.chart_type,
            "title": self.title,
            "categories": list(self.categories),
            "series": [{"name": s.get("name", ""), "values": list(s.get("values", []))} for s in self.series],
            "stacked": self.stacked,
            "category_col": self.category_col,
            "series_cols": list(self.series_cols),
        }

    @classmethod
    def from_dict(cls, data: Any) -> "ChartSpec | None":
        if not data or not isinstance(data, dict):
            return None
        return cls(
            chart_type=_text(data.get("chart_type"), "bar"),
            title=_text(data.get("title")),
            categories=[_text(c) for c in (data.get("categories") or [])],
            series=data.get("series") or [],
            stacked=bool(data.get("stacked", False)),
            category_col=data.get("category_col"),
            series_cols=data.get("series_cols") or [],
        ).normalized()


@dataclass
class Section:
    id: str = field(default_factory=lambda: new_id("sec"))
    kind: str = "content"  # cover | content | metrics | table | chart | quote | closing
    layout: str = "auto"
    title: str = ""
    subtitle: str = ""
    bullets: list[str] = field(default_factory=list)
    body: str = ""
    callout: str = ""
    notes: str = ""
    code: str = ""
    code_lang: str = ""
    image: str | None = None
    image_caption: str = ""
    table: TableData | None = None
    chart: ChartSpec | None = None
    metrics: list[dict[str, str]] = field(default_factory=list)

    def normalized(self) -> "Section":
        kind = _text(self.kind, "content").lower().strip()
        if kind not in SECTION_KINDS:
            kind = "content"
        layout = _text(self.layout, "auto").lower().strip()
        if layout not in SECTION_LAYOUTS:
            layout = "auto"
        bullets = self.bullets
        if isinstance(bullets, str):
            bullets = [b for b in bullets.splitlines()]
        clean_bullets = [_text(b).strip() for b in (bullets or []) if _text(b).strip()]
        metrics: list[dict[str, str]] = []
        for m in self.metrics or []:
            if isinstance(m, dict):
                value = _text(m.get("value")).strip()
                label = _text(m.get("label")).strip()
            elif isinstance(m, (list, tuple)) and len(m) >= 2:
                value, label = _text(m[0]).strip(), _text(m[1]).strip()
            else:
                continue
            if value or label:
                metrics.append({"value": value, "label": label})
        image = self.image.strip() if isinstance(self.image, str) and self.image.strip() else None
        table = self.table.normalized() if isinstance(self.table, TableData) else TableData.from_dict(self.table)
        if table is not None and table.is_empty():
            table = None
        chart = self.chart.normalized() if isinstance(self.chart, ChartSpec) else ChartSpec.from_dict(self.chart)
        if chart is not None and not chart.series and not chart.series_cols:
            chart = None
        return Section(
            id=_text(self.id) or new_id("sec"),
            kind=kind,
            layout=layout,
            title=_text(self.title),
            subtitle=_text(self.subtitle),
            bullets=clean_bullets,
            body=_text(self.body),
            callout=_text(self.callout),
            notes=_text(self.notes),
            code=_text(self.code).rstrip(),
            code_lang=_text(self.code_lang).strip().lower(),
            image=image,
            image_caption=_text(self.image_caption),
            table=table,
            chart=chart,
            metrics=metrics,
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "kind": self.kind,
            "layout": self.layout,
            "title": self.title,
            "subtitle": self.subtitle,
            "bullets": list(self.bullets),
            "body": self.body,
            "callout": self.callout,
            "notes": self.notes,
            "code": self.code,
            "code_lang": self.code_lang,
            "image": self.image,
            "image_caption": self.image_caption,
            "table": self.table.to_dict() if self.table else None,
            "chart": self.chart.to_dict() if self.chart else None,
            "metrics": [dict(m) for m in self.metrics],
        }

    @classmethod
    def from_dict(cls, data: Any) -> "Section":
        if not isinstance(data, dict):
            return cls()
        return cls(
            id=_text(data.get("id")) or new_id("sec"),
            kind=_text(data.get("kind"), "content"),
            layout=_text(data.get("layout"), "auto"),
            title=_text(data.get("title")),
            subtitle=_text(data.get("subtitle")),
            bullets=data.get("bullets") or [],
            body=_text(data.get("body")),
            callout=_text(data.get("callout")),
            notes=_text(data.get("notes")),
            code=_text(data.get("code")),
            code_lang=_text(data.get("code_lang")),
            image=data.get("image"),
            image_caption=_text(data.get("image_caption")),
            table=TableData.from_dict(data.get("table")),
            chart=ChartSpec.from_dict(data.get("chart")),
            metrics=data.get("metrics") or [],
        ).normalized()

    def copy(self) -> "Section":
        clone = Section.from_dict(self.to_dict())
        clone.id = new_id("sec")
        return clone


@dataclass
class SheetModel:
    id: str = field(default_factory=lambda: new_id("sheet"))
    name: str = "Hoja1"
    title: str = ""
    subtitle: str = ""
    headers: list[str] = field(default_factory=list)
    rows: list[list[str]] = field(default_factory=list)
    column_formats: dict[str, str] = field(default_factory=dict)
    total_rows: list[int] = field(default_factory=list)
    chart: ChartSpec | None = None

    def header_index(self, name: str) -> int | None:
        name = (name or "").strip().lower()
        for i, h in enumerate(self.headers):
            if h.strip().lower() == name:
                return i
        return None

    def numeric_columns(self) -> list[int]:
        """Columnas que no son claramente de texto (para proponer series de gráfico)."""
        result = []
        for i, h in enumerate(self.headers):
            fmt = self.column_formats.get(h, "text")
            if fmt in ("currency", "number", "integer", "percent"):
                result.append(i)
        return result

    def normalized(self, used_names: list[str] | None = None) -> "SheetModel":
        headers = [_text(h).strip() for h in (self.headers or [])]
        raw_rows = self.rows or []
        rows: list[list[str]] = []
        for row in raw_rows:
            if isinstance(row, (list, tuple)):
                rows.append([_clean_cell_string(c).strip() if isinstance(c, str) else _clean_cell_string(c) for c in row])
            elif row is None:
                rows.append([])
            else:
                rows.append([_clean_cell_string(row)])
        width = max([len(headers)] + [len(r) for r in rows] + [0])
        if width == 0:
            headers = ["Columna 1", "Columna 2", "Columna 3"]
            width = 3
        while len(headers) < width:
            headers.append(f"Columna {len(headers) + 1}")
        if len(headers) > width:
            headers = headers[:width]
        for i, h in enumerate(headers):
            if not h:
                headers[i] = f"Columna {i + 1}"
        for r in rows:
            if len(r) < width:
                r.extend([""] * (width - len(r)))
            elif len(r) > width:
                del r[width:]

        # Formatos por columna: aceptar claves por nombre o por índice numérico
        formats: dict[str, str] = {}
        src_formats = self.column_formats or {}
        idx_to_header = {i: h for i, h in enumerate(headers)}
        for key, value in src_formats.items():
            fmt = _text(value).lower().strip()
            if fmt not in SHEET_FORMATS:
                fmt = "text"
            target = idx_to_header.get(len(formats))
            if isinstance(key, int) or (isinstance(key, str) and key.isdigit()):
                target = idx_to_header.get(int(key), target)
            else:
                found = None
                for h in headers:
                    if h.strip().lower() == str(key).strip().lower():
                        found = h
                        break
                if found is None and str(key).strip() in headers:
                    found = str(key).strip()
                target = found or target
            if target is not None:
                formats[target] = fmt
        for h in headers:
            formats.setdefault(h, "text")

        # Filas de totales
        total_rows: list[int] = []
        for r in self.total_rows or []:
            try:
                idx = int(r)
            except (TypeError, ValueError):
                continue
            if 0 <= idx < len(rows) and idx not in total_rows:
                total_rows.append(idx)
        total_rows.sort()

        # Nombre de hoja válido y único
        name = re.sub(r"[\[\]:*?/\\]", " ", _text(self.name, "Hoja")).strip() or "Hoja"
        name = name[:31].strip() or "Hoja"
        existing = [n.strip().lower() for n in (used_names or []) if n and n.strip()]
        candidate = name
        suffix = 2
        while candidate.strip().lower() in existing:
            tail = f" {suffix}"
            candidate = name[: 31 - len(tail)] + tail
            suffix += 1

        chart = self.chart.normalized() if isinstance(self.chart, ChartSpec) else ChartSpec.from_dict(self.chart)
        if chart is not None:
            if chart.category_col is None or not (0 <= chart.category_col < len(headers)):
                chart.category_col = 0
            chart.series_cols = [c for c in chart.series_cols if 0 <= c < len(headers)]
            if not chart.series_cols:
                numeric = [i for i, h in enumerate(headers) if formats.get(h) in ("currency", "number", "integer", "percent")]
                chart.series_cols = numeric[:3] or [min(1, len(headers) - 1)]
            if not chart.series and not chart.series_cols:
                chart = None

        return SheetModel(
            id=_text(self.id) or new_id("sheet"),
            name=candidate,
            title=_text(self.title),
            subtitle=_text(self.subtitle),
            headers=headers,
            rows=rows,
            column_formats=formats,
            total_rows=total_rows,
            chart=chart,
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "name": self.name,
            "title": self.title,
            "subtitle": self.subtitle,
            "headers": list(self.headers),
            "rows": [list(r) for r in self.rows],
            "column_formats": dict(self.column_formats),
            "total_rows": list(self.total_rows),
            "chart": self.chart.to_dict() if self.chart else None,
        }

    @classmethod
    def from_dict(cls, data: Any) -> "SheetModel":
        if not isinstance(data, dict):
            return cls()
        return cls(
            id=_text(data.get("id")) or new_id("sheet"),
            name=_text(data.get("name"), "Hoja"),
            title=_text(data.get("title")),
            subtitle=_text(data.get("subtitle")),
            headers=[_text(h) for h in (data.get("headers") or [])],
            rows=data.get("rows") or [],
            column_formats=data.get("column_formats") or {},
            total_rows=data.get("total_rows") or [],
            chart=ChartSpec.from_dict(data.get("chart")),
        ).normalized()


# ---------------------------------------------------------------------------
# Documento
# ---------------------------------------------------------------------------


@dataclass
class DocumentModel:
    title: str = "Documento sin título"
    subtitle: str = ""
    author: str = ""
    company: str = ""
    date: str = ""
    client: str = ""
    tone: str = "ejecutivo"
    palette: str = "Corporativo Azul"
    focus: str = "pack"
    provider: str = "manual"
    template_path: str = ""
    template_kind: str = ""
    sections: list[Section] = field(default_factory=list)
    sheets: list[SheetModel] = field(default_factory=list)
    filter_log: list[str] = field(default_factory=list)

    # -- utilidades ---------------------------------------------------------
    def narrative_sections(self) -> list[Section]:
        return list(self.sections)

    def has_narrative(self) -> bool:
        return bool(self.sections)

    def has_sheets(self) -> bool:
        return bool(self.sheets)

    def normalized(self) -> "DocumentModel":
        tone = self.tone if self.tone in TONES else "ejecutivo"
        focus = self.focus if self.focus in FOCUS_OPTIONS else "pack"
        sections = [s.normalized() for s in (self.sections or []) if isinstance(s, Section)]
        sheets: list[SheetModel] = []
        for s in self.sheets or []:
            if not isinstance(s, SheetModel):
                continue
            norm = s.normalized(used_names=[x.name for x in sheets])
            sheets.append(norm)
        return DocumentModel(
            title=_text(self.title) or "Documento sin título",
            subtitle=_text(self.subtitle),
            author=_text(self.author),
            company=_text(self.company),
            date=_text(self.date),
            client=_text(self.client),
            tone=tone,
            palette=_text(self.palette) or "Corporativo Azul",
            focus=focus,
            provider=_text(self.provider) or "manual",
            template_path=_text(self.template_path),
            template_kind=_text(self.template_kind),
            sections=sections,
            sheets=sheets,
            filter_log=[_text(x) for x in (self.filter_log or [])],
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "title": self.title,
            "subtitle": self.subtitle,
            "author": self.author,
            "company": self.company,
            "date": self.date,
            "client": self.client,
            "tone": self.tone,
            "palette": self.palette,
            "focus": self.focus,
            "provider": self.provider,
            "template_path": self.template_path,
            "template_kind": self.template_kind,
            "sections": [s.to_dict() for s in self.sections],
            "sheets": [s.to_dict() for s in self.sheets],
            "filter_log": list(self.filter_log),
        }

    @classmethod
    def from_dict(cls, data: Any) -> "DocumentModel":
        if not isinstance(data, dict):
            return cls()
        return cls(
            title=_text(data.get("title")),
            subtitle=_text(data.get("subtitle")),
            author=_text(data.get("author")),
            company=_text(data.get("company")),
            date=_text(data.get("date")),
            client=_text(data.get("client")),
            tone=_text(data.get("tone"), "ejecutivo"),
            palette=_text(data.get("palette"), "Corporativo Azul"),
            focus=_text(data.get("focus"), "pack"),
            provider=_text(data.get("provider"), "manual"),
            template_path=_text(data.get("template_path")),
            template_kind=_text(data.get("template_kind")),
            sections=[Section.from_dict(s) for s in (data.get("sections") or [])],
            sheets=[SheetModel.from_dict(s) for s in (data.get("sheets") or [])],
            filter_log=list(data.get("filter_log") or []),
        ).normalized()

    def stats(self) -> dict[str, int]:
        images = sum(1 for s in self.sections if s.image)
        tables = sum(1 for s in self.sections if s.table) + sum(1 for s in self.sheets if s.rows)
        charts = sum(1 for s in self.sections if s.chart) + sum(1 for s in self.sheets if s.chart)
        return {
            "sections": len(self.sections),
            "sheets": len(self.sheets),
            "images": images,
            "tables": tables,
            "charts": charts,
        }


# ---------------------------------------------------------------------------
# Brief de creación
# ---------------------------------------------------------------------------


@dataclass
class Brief:
    topic: str = ""
    audience: str = ""
    objective: str = ""
    context: str = ""
    tone: str = "ejecutivo"
    palette: str = "Corporativo Azul"
    focus: str = "pack"
    num_sections: int = 7
    title: str = ""
    author: str = ""
    company: str = ""
    client: str = ""
    template_path: str = ""
    template_kind: str = ""

    def normalized(self) -> "Brief":
        try:
            n = int(self.num_sections)
        except (TypeError, ValueError):
            n = 7
        return Brief(
            topic=_text(self.topic).strip(),
            audience=_text(self.audience).strip(),
            objective=_text(self.objective).strip(),
            context=_text(self.context).strip(),
            tone=self.tone if self.tone in TONES else "ejecutivo",
            palette=_text(self.palette) or "Corporativo Azul",
            focus=self.focus if self.focus in FOCUS_OPTIONS else "pack",
            num_sections=max(3, min(14, n)),
            title=_text(self.title).strip(),
            author=_text(self.author).strip(),
            company=_text(self.company).strip(),
            client=_text(self.client).strip(),
            template_path=_text(self.template_path).strip(),
            template_kind=_text(self.template_kind).strip().lower(),
        )
