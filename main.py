"""DocuStudio Pro · interfaz de escritorio (Flet 1.1.4).

Una sola ventana con barra lateral (Crear, Editor, Texto & Anti-IA, Multimedia, Excel, Exportar):
- Crear: brief + tono + paleta/plantilla + motor (manual o IA con clave en RAM).
- Editor: tarjetas plegables por sección (texto, bullets, métricas, tabla, gráfico,
  imagen) con reordenar, duplicar, eliminar y filtro Anti-IA.
- Texto & Anti-IA: estudio para pegar/redactar textos libres, limpiar clichés de IA,
  editar el resultado e insertarlo en el documento.
- Multimedia: extraer imágenes/tablas de PDF/PPTX/DOCX/XLSX, fotos Unsplash/Pexels
  y diagramas Mermaid Ink; todo se inserta en la sección destino con un clic.
- Excel: rejilla editable con fórmulas, totales, formatos y gráfico nativo.
- Exportar: .pptx, .docx, .xlsx, PDF informe A4 y PDF diapositivas 16:9.

Privacidad: las claves viven en RAM salvo «Recordar en este PC»; los archivos de
sesión están en la carpeta temporal y se borran al cerrar.
"""

from __future__ import annotations

import asyncio
import hashlib
import inspect
import json
import os
import re
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import webbrowser
from pathlib import Path
from typing import Any

import flet as ft

from core import __version__ as APP_VERSION
from core import ai_engine, anti_ia, media_extractor, privacy
from core.ai_engine import (
    API_KEY_URLS,
    FOCUS_DESCRIPTIONS,
    FOCUS_LABELS,
    PROVIDERS,
    TONE_DESCRIPTIONS,
    TONE_LABELS,
    AIEngineError,
    default_model,
    export_filename,
    template_kind_from_path,
)
from core.formula_eval import cell_display, evaluate_sheet, index_to_col
from core.media_extractor import MediaError
from core.models import (
    CHART_TYPES,
    FOCUS_OPTIONS,
    SHEET_FORMATS,
    TONES,
    Brief,
    ChartSpec,
    DocumentModel,
    Section,
    SheetModel,
    TableData,
    new_id,
)
from core.markdown_parser import InputParseError, extract_text_from_file
from core.palettes import (
    EDITORIAL_STYLES,
    PALETTES,
    Palette,
    get_palette,
    get_style,
    mix,
    normalize_hex,
    palette_from_office_template,
    resolve_document_palette,
)

APP_NAME = "DocuStudio Pro"
APP_TAGLINE = "Documentos ejecutivos, sin complicaciones"

# ---------------------------------------------------------------------------
# Tema visual de la interfaz (independiente de la paleta del documento)
# ---------------------------------------------------------------------------

UI_LIGHT: dict[str, str] = {
    "bg": "#F4F6FA",
    "surface": "#FFFFFF",
    "surface_alt": "#F8FAFC",
    "sidebar": "#FFFFFF",
    "text": "#0F172A",
    "muted": "#475569",
    "border": "#E2E8F0",
    "primary": "#1D4ED8",
    "primary_soft": "#DBEAFE",
    "on_primary": "#FFFFFF",
    "accent": "#0284C7",
    "success": "#15803D",
    "success_bg": "#ECFDF5",
    "warning": "#B45309",
    "warning_bg": "#FFFBEB",
    "danger": "#B91C1C",
    "danger_bg": "#FEF2F2",
    "chip": "#F1F5F9",
    "input_bg": "#FFFFFF",
}

UI_DARK: dict[str, str] = {
    "bg": "#0A101D",
    "surface": "#121B2E",
    "surface_alt": "#192540",
    "sidebar": "#0E1627",
    "text": "#F1F5F9",
    "muted": "#9AA9C0",
    "border": "#253653",
    "primary": "#38BDF8",
    "primary_soft": "#15304A",
    "on_primary": "#06131F",
    "accent": "#F59E0B",
    "success": "#4ADE80",
    "success_bg": "#123524",
    "warning": "#FBBF24",
    "warning_bg": "#3A2A0A",
    "danger": "#F87171",
    "danger_bg": "#3B1414",
    "chip": "#1B2942",
    "input_bg": "#0E1627",
}

KIND_LABELS: dict[str, str] = {
    "cover": "Portada",
    "content": "Contenido",
    "metrics": "Métricas",
    "table": "Tabla",
    "chart": "Gráfico",
    "quote": "Cita",
    "closing": "Cierre",
}

LAYOUT_LABELS: dict[str, str] = {
    "auto": "Automático",
    "bullets": "Viñetas",
    "image_right": "Imagen a la derecha",
    "image_full": "Imagen a pantalla completa",
    "metrics": "Métricas",
    "table": "Tabla",
    "chart": "Gráfico",
    "quote": "Cita",
}

CHART_TYPE_LABELS: dict[str, str] = {
    "bar": "Barras",
    "line": "Líneas",
    "pie": "Circular",
    "doughnut": "Anillos",
}

SHEET_FORMAT_LABELS: dict[str, str] = {
    "text": "Texto",
    "number": "Número",
    "currency": "Moneda €",
    "percent": "Porcentaje",
    "integer": "Entero",
}

EXPORT_FORMATS: dict[str, dict[str, Any]] = {
    "pptx": {
        "ext": "pptx",
        "title": "Presentación PowerPoint",
        "desc": "Diapositivas 16:9 con notas del orador, tablas y gráficos nativos.",
        "icon": ft.Icons.SLIDESHOW,
        "button": "Exportar .pptx",
        "suffix": "",
    },
    "docx": {
        "ext": "docx",
        "title": "Informe Word",
        "desc": "Documento A4 con portada, índice, tablas, imágenes y gráficos.",
        "icon": ft.Icons.DESCRIPTION,
        "button": "Exportar .docx",
        "suffix": "",
    },
    "xlsx": {
        "ext": "xlsx",
        "title": "Libro Excel",
        "desc": "Fórmulas reales, formatos de número, filas de totales y gráficos nativos.",
        "icon": ft.Icons.TABLE_CHART,
        "button": "Exportar .xlsx",
        "suffix": "",
    },
    "pdf_report": {
        "ext": "pdf",
        "title": "PDF Informe (A4)",
        "desc": "Portada a color, índice, secciones, tablas y gráficos listos para imprimir.",
        "icon": ft.Icons.PICTURE_AS_PDF,
        "button": "Exportar PDF informe",
        "suffix": "informe",
    },
    "pdf_slides": {
        "ext": "pdf",
        "title": "PDF Diapositivas (16:9)",
        "desc": "La narrativa en formato presentación, lista para proyectar o enviar.",
        "icon": ft.Icons.PICTURE_AS_PDF,
        "button": "Exportar PDF diapositivas",
        "suffix": "diapositivas",
    },
}

EMPTY_FORM: dict[str, str] = {
    "topic": "",
    "title": "",
    "audience": "",
    "objective": "",
    "context": "",
    "universal_input": "",
    "output_priority": "pdf_slides",
    "author": "",
    "company": "",
    "client": "",
    "tone": "ejecutivo",
    "focus": "presentation",
    "palette": "Informe Técnico / Ing. Informática",
    "num_sections": "7",
    "provider": "manual",
    "model": "",
    "template_path": "",
    "template_kind": "",
}

DEMO_FORM: dict[str, str] = {
    "topic": "Plataforma de inventarios para pymes",
    "title": "",
    "audience": "dirección general",
    "objective": "reducir un 30% el tiempo de gestión de inventario",
    "context": "",
    "universal_input": "",
    "output_priority": "pdf_slides",
    "author": "",
    "company": "",
    "client": "",
    "tone": "ejecutivo",
    "focus": "presentation",
    "palette": "Informe Técnico / Ing. Informática",
    "num_sections": "7",
    "provider": "manual",
    "model": "",
    "template_path": "",
    "template_kind": "",
}


# ---------------------------------------------------------------------------
# Utilidades sueltas
# ---------------------------------------------------------------------------


def parse_numbers(text: str) -> list[float]:
    """Convierte «120, 140; 160» en [120.0, 140.0, 160.0] (decimales con punto)."""
    values: list[float] = []
    for token in re.split(r"[;,\s]+", (text or "").strip()):
        token = token.replace("€", "").replace("%", "").replace(" ", "")
        if not token:
            continue
        try:
            values.append(float(token))
        except ValueError:
            try:
                values.append(float(token.replace(".", "").replace(",", ".")))
            except ValueError:
                values.append(0.0)
    return values


def parse_categories(text: str) -> list[str]:
    return [c.strip() for c in re.split(r"[;,]+", text or "") if c.strip()]


def fmt_size(num: int | float) -> str:
    size = float(num or 0)
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024 or unit == "GB":
            return f"{size:.0f} {unit}" if unit == "B" else f"{size:.1f} {unit}"
        size /= 1024
    return f"{size:.1f} GB"


def ensure_ext(path: str, ext: str) -> str:
    ext = ext.lstrip(".").lower()
    if path.lower().endswith("." + ext):
        return path
    return path + "." + ext


def default_chart(title: str = "") -> ChartSpec:
    return ChartSpec(
        chart_type="bar",
        title=title or "Evolución por trimestre",
        categories=["T1", "T2", "T3", "T4"],
        series=[
            {"name": "2026", "values": [120.0, 140.0, 160.0, 180.0]},
            {"name": "2027", "values": [150.0, 175.0, 205.0, 240.0]},
        ],
    ).normalized()


def default_table() -> TableData:
    return TableData(
        headers=["Concepto", "Opción A", "Opción B"],
        rows=[
            ["Coste inicial", "12.000 €", "28.000 €"],
            ["Plazo", "8 semanas", "14 semanas"],
            ["Retorno estimado", "6 meses", "12 meses"],
        ],
    ).normalized()


def default_metrics() -> list[dict[str, str]]:
    return [
        {"value": "30%", "label": "Menos tiempo de gestión"},
        {"value": "8 semanas", "label": "Plazo de puesta en marcha"},
        {"value": "6 meses", "label": "Retorno de la inversión"},
    ]


# ---------------------------------------------------------------------------
# Aplicación
# ---------------------------------------------------------------------------


class App:
    def __init__(self, page: ft.Page) -> None:
        self.page = page
        self.dark = False
        self.nav = "crear"
        self.closed = False
        self.busy: str | None = None
        self.toast: tuple[str, str] | None = None
        self._toast_seq = 0

        self.session_dir: Path = privacy.start_session()
        self.file_picker = ft.FilePicker()

        saved = privacy.load_remembered_keys()
        self.remember_keys = bool(saved)
        self.keys: dict[str, str] = {name: saved.get(name, "") for name in privacy.KEY_NAMES}

        self.preview_cache: dict[str, str] = {}
        self.chart_cache: dict[str, str] = {}
        self.expanded: set[str] = set()
        self.active_sheet = 0
        self.media_target = ""
        self.media_tab = "extraer"
        self.photo_source = "unsplash"
        self.photo_query = ""
        self.photo_results: list[Any] = []
        self.extract_results: list[Any] = []
        self.mermaid_code = media_extractor.MERMAID_EXAMPLES["Flujo"]
        self.mermaid_example_key = "Flujo"
        self.mermaid_preview: str | None = None
        self.export_history: list[dict[str, Any]] = []
        self.last_export_folder = ""

        # Estado del estudio Texto & Anti-IA
        self.texto_raw: str = ""
        self.texto_mode: str = "clean"
        self.texto_title: str = ""
        self.texto_output: str = ""
        self.texto_notes: str = ""
        self.texto_changes: list[str] = []
        self.texto_detected: list[str] = []
        self.texto_bullets: list[str] = []

        # Referencias para actualizaciones rápidas sin reconstruir toda la página
        self._toast_host: ft.Container | None = None
        self._section_ui: dict[str, tuple[ft.Column, ft.IconButton, ft.Container]] = {}

        self.form: dict[str, str] = dict(EMPTY_FORM)
        self.show_advanced_create: bool = False
        self.last_direct_export_path: str = ""
        self.doc: DocumentModel = DocumentModel(
            title="Documento sin título",
            palette="Informe Técnico / Ing. Informática",
            focus="presentation",
        )
        self._init_selection()

    # -- estado derivado ----------------------------------------------------

    @property
    def U(self) -> dict[str, str]:
        return UI_DARK if self.dark else UI_LIGHT

    def tint(self, color: str, amount: float = 0.86) -> str:
        try:
            return mix(color, self.U["surface"], amount)
        except Exception:
            return self.U["action"] if "action" in self.U else self.U["surface_alt"]

    def input_border(self, radius: int = 10) -> dict[Any, Any]:
        """Borde de campos de texto y desplegables (normal y enfocado) sin APIs obsoletas."""
        U = self.U
        return {
            ft.ControlState.DEFAULT: ft.OutlineInputBorder(border_radius=radius, side=ft.BorderSide(1, U["border"])),
            ft.ControlState.FOCUSED: ft.OutlineInputBorder(border_radius=radius, side=ft.BorderSide(1.6, U["primary"])),
        }

    @property
    def palette(self) -> Palette:
        derived, from_template = resolve_document_palette(self.doc)
        if from_template:
            return derived
        return get_palette(self.doc.palette)

    def _demo_document(self) -> DocumentModel:
        try:
            doc = ai_engine.generate(self.form_brief())
        except Exception:
            doc = DocumentModel(title="Documento de ejemplo", palette="Corporativo Azul", focus="pack")
        return doc.normalized()

    def form_brief(self) -> Brief:
        f = self.form
        try:
            n = int(str(f.get("num_sections", "7")))
        except (TypeError, ValueError):
            n = 7
        return Brief(
            topic=f.get("topic", ""),
            title=f.get("title", ""),
            audience=f.get("audience", ""),
            objective=f.get("objective", ""),
            context=f.get("context", ""),
            tone=f.get("tone", "ejecutivo"),
            palette=f.get("palette", "Corporativo Azul"),
            focus=f.get("focus", "pack"),
            num_sections=n,
            author=f.get("author", ""),
            company=f.get("company", ""),
            client=f.get("client", ""),
            template_path=f.get("template_path", ""),
            template_kind=f.get("template_kind", ""),
        )

    def set_document(self, doc: DocumentModel) -> None:
        self.doc = doc.normalized()
        self.expanded = set()
        for section in self.doc.sections:
            if section.kind != "cover":
                self.expanded.add(section.id)
                break
        self.active_sheet = 0
        targets = self.target_sections()
        valid_ids = {s.id for s in targets}
        if self.media_target not in valid_ids:
            self.media_target = targets[0].id if targets else ""
        self.photo_results = []
        self.extract_results = []
        self.mermaid_preview = None
        self.chart_cache.clear()

    def _init_selection(self) -> None:
        self.expanded = set()
        for section in self.doc.sections:
            if section.kind != "cover":
                self.expanded.add(section.id)
                break
        targets = self.target_sections()
        self.media_target = targets[0].id if targets else ""

    def target_sections(self) -> list[Section]:
        return [s for s in self.doc.sections if s.kind not in ("cover", "closing", "quote")]

    def target_section(self) -> Section | None:
        for section in self.target_sections():
            if section.id == self.media_target:
                return section
        targets = self.target_sections()
        return targets[0] if targets else None

    # -- avisos, render y cierre ---------------------------------------------

    def apply_theme(self) -> None:
        self.page.theme_mode = ft.ThemeMode.DARK if self.dark else ft.ThemeMode.LIGHT
        self.page.bgcolor = self.U["bg"]

    def render(self) -> None:
        if self.closed:
            return
        self.apply_theme()
        self._section_ui.clear()
        self.page.controls.clear()
        self.page.controls.append(self.build_root())
        try:
            self.page.update()
        except Exception:
            pass

    def render_safe(self) -> None:
        try:
            self.render()
        except Exception:
            pass

    def _refresh_toast(self) -> bool:
        if self._toast_host is None:
            return False
        if self.toast is None:
            self._toast_host.visible = False
            self._toast_host.content = None
        else:
            self._toast_host.content = self.build_toast()
            self._toast_host.visible = True
        try:
            self._toast_host.update()
            return True
        except Exception:
            return False

    def notify(self, message: str, kind: str = "info", render: bool = True) -> None:
        self.toast = (message, kind)
        self._toast_seq += 1
        seq = self._toast_seq
        if render:
            self.render()
        try:
            self.page.run_task(self._clear_toast, seq)
        except Exception:
            pass

    async def _clear_toast(self, seq: int) -> None:
        await asyncio.sleep(6.5)
        if self.closed:
            return
        if self._toast_seq == seq and self.toast is not None:
            self.toast = None
            if not self._refresh_toast():
                self.render_safe()

    def dismiss_toast(self, e: Any = None) -> None:
        self.toast = None
        self._toast_seq += 1
        if not self._refresh_toast():
            self.render()

    def go(self, nav: str) -> None:
        if self.nav == nav:
            return
        self.nav = nav
        self.toast = None
        self.render()

    def toggle_dark(self, e: Any) -> None:
        self.dark = bool(e.control.value)
        self.render()

    def on_page_close(self, e: Any = None) -> None:
        self.closed = True
        privacy.cleanup_session()

    async def _shutdown(self) -> None:
        self.closed = True
        privacy.cleanup_session()
        try:
            result = self.page.window.close()
            if inspect.isawaitable(result):
                await result
        except Exception:
            pass

    # -- widgets base ---------------------------------------------------------

    def card(
        self,
        content: Any,
        padding: int = 18,
        expand: bool | int | None = None,
        bg: str | None = None,
        border_color: str | None = None,
        radius: int = 14,
    ) -> ft.Container:
        U = self.U
        shadow = (
            ft.BoxShadow(spread_radius=0, blur_radius=12, color="#0F172A0D", offset=ft.Offset(0, 2))
            if not self.dark
            else None
        )
        return ft.Container(
            content=content,
            padding=padding,
            bgcolor=bg or U["surface"],
            border_radius=radius,
            border=ft.Border.all(1, border_color or U["border"]),
            shadow=shadow,
            expand=expand,
        )

    def text_field(
        self,
        label: str,
        value: str,
        on_change: Any = None,
        hint: str | None = None,
        multiline: bool = False,
        min_lines: int = 1,
        max_lines: int = 1,
        password: bool = False,
        expand: bool | int | None = None,
        width: float | None = None,
        on_submit: Any = None,
        on_blur: Any = None,
        dense: bool = False,
        text_size: float = 13,
        read_only: bool = False,
        font_family: str | None = None,
        helper: str | None = None,
        prefix_icon: Any = None,
    ) -> ft.TextField:
        U = self.U
        kwargs: dict[str, Any] = dict(
            label=label,
            value=value if value is not None else "",
            on_change=on_change,
            border=self.input_border(10),
            filled=True,
            bgcolor=U["input_bg"],
            text_size=text_size,
            color=U["text"],
            label_style=ft.TextStyle(size=12, color=U["muted"]),
            hint_style=ft.TextStyle(size=12, color=U["muted"]),
            content_padding=ft.Padding.symmetric(horizontal=12, vertical=7 if dense else 11),
            dense=dense,
            read_only=read_only,
            multiline=multiline,
            min_lines=min_lines,
            max_lines=max_lines,
            expand=expand,
            width=width,
            on_submit=on_submit,
            on_blur=on_blur,
            helper=helper,
            prefix_icon=prefix_icon,
        )
        if hint:
            kwargs["hint_text"] = hint
        if password:
            kwargs["password"] = True
            kwargs["can_reveal_password"] = True
        if font_family:
            kwargs["text_style"] = ft.TextStyle(size=text_size, color=U["text"], font_family=font_family)
        return ft.TextField(**kwargs)

    def dropdown(
        self,
        label: str,
        options: list[tuple[str, str]],
        value: str | None,
        on_select: Any,
        width: float | None = None,
        expand: bool | int | None = None,
        text_size: float = 12.5,
    ) -> ft.Dropdown:
        U = self.U
        keys = [k for k, _ in options]
        chosen = value if value in keys else (keys[0] if keys else None)
        return ft.Dropdown(
            label=label,
            value=chosen,
            options=[ft.DropdownOption(key=k, text=t) for k, t in options],
            on_select=on_select,
            width=width,
            expand=expand,
            border=self.input_border(10),
            filled=True,
            bgcolor=U["input_bg"],
            color=U["text"],
            text_size=text_size,
            dense=True,
            label_style=ft.TextStyle(size=12, color=U["muted"]),
            text_style=ft.TextStyle(size=text_size, color=U["text"]),
        )

    def btn(
        self,
        text: str,
        icon: Any = None,
        on_click: Any = None,
        kind: str = "primary",
        disabled: bool = False,
        tooltip: str | None = None,
        width: float | None = None,
    ) -> Any:
        U = self.U
        shape = ft.RoundedRectangleBorder(radius=10)
        kwargs: dict[str, Any] = dict(content=text, on_click=on_click, disabled=disabled, tooltip=tooltip)
        if icon is not None:
            kwargs["icon"] = icon
        if width is not None:
            kwargs["width"] = width
        if kind == "primary":
            kwargs["style"] = ft.ButtonStyle(bgcolor=U["primary"], color=U["on_primary"], icon_color=U["on_primary"], shape=shape)
            return ft.FilledButton(**kwargs)
        if kind == "tonal":
            kwargs["style"] = ft.ButtonStyle(bgcolor=self.tint(U["primary"], 0.84), color=U["primary"], icon_color=U["primary"], shape=shape)
            return ft.FilledTonalButton(**kwargs)
        if kind == "danger":
            kwargs["style"] = ft.ButtonStyle(bgcolor=U["danger"], color="#FFFFFF", icon_color="#FFFFFF", shape=shape)
            return ft.FilledButton(**kwargs)
        if kind == "outline":
            kwargs["style"] = ft.ButtonStyle(color=U["text"], icon_color=U["text"], side=ft.BorderSide(1, U["border"]), shape=shape)
            return ft.OutlinedButton(**kwargs)
        if kind == "outline_danger":
            kwargs["style"] = ft.ButtonStyle(color=U["danger"], icon_color=U["danger"], side=ft.BorderSide(1, U["danger"]), shape=shape)
            return ft.OutlinedButton(**kwargs)
        # text
        kwargs["style"] = ft.ButtonStyle(color=U["primary"], icon_color=U["primary"], shape=shape)
        return ft.TextButton(**kwargs)

    def icon_btn(
        self,
        icon: Any,
        on_click: Any,
        tooltip: str = "",
        color: str | None = None,
        disabled: bool = False,
        icon_size: float = 20,
    ) -> ft.IconButton:
        U = self.U
        return ft.IconButton(
            icon=icon,
            icon_color=color or U["muted"],
            icon_size=icon_size,
            on_click=on_click,
            tooltip=tooltip or None,
            disabled=disabled,
        )

    def pill(
        self,
        text: str,
        active: bool,
        on_click: Any,
        icon: Any = None,
        badge: str | None = None,
    ) -> ft.Container:
        U = self.U
        fg = U["on_primary"] if active else U["text"]
        children: list[Any] = []
        if icon is not None:
            children.append(ft.Icon(icon, size=16, color=fg))
        children.append(ft.Text(text, size=12.5, weight=ft.FontWeight.W_600 if active else ft.FontWeight.NORMAL, color=fg))
        if badge:
            children.append(
                ft.Container(
                    bgcolor=U["on_primary"] if active else U["surface"],
                    border_radius=10,
                    padding=ft.Padding.symmetric(horizontal=6, vertical=1),
                    content=ft.Text(str(badge), size=10.5, weight=ft.FontWeight.BOLD, color=U["primary"] if active else U["muted"]),
                )
            )
        return ft.Container(
            content=ft.Row(children, spacing=6, tight=True, vertical_alignment=ft.CrossAxisAlignment.CENTER),
            bgcolor=U["primary"] if active else U["chip"],
            border=ft.Border.all(1, U["primary"] if active else U["border"]),
            border_radius=20,
            padding=ft.Padding.symmetric(horizontal=13, vertical=8),
            on_click=on_click,
        )

    def stat_chip(self, value: Any, label: str) -> ft.Container:
        U = self.U
        return ft.Container(
            bgcolor=U["surface_alt"],
            border_radius=10,
            padding=ft.Padding.symmetric(horizontal=12, vertical=8),
            border=ft.Border.all(1, U["border"]),
            content=ft.Row(
                [
                    ft.Text(str(value), size=15, weight=ft.FontWeight.BOLD, color=U["primary"]),
                    ft.Text(label, size=11.5, color=U["muted"]),
                ],
                spacing=6,
                vertical_alignment=ft.CrossAxisAlignment.CENTER,
            ),
        )

    def sub_label(self, text: str) -> ft.Text:
        return ft.Text(text, size=12, weight=ft.FontWeight.W_600, color=self.U["muted"])

    def page_header(self, title: str, subtitle: str) -> ft.Row:
        U = self.U
        doc_title = self.doc.title or "Documento sin título"
        pill = ft.Container(
            bgcolor=U["surface"],
            border_radius=20,
            padding=ft.Padding.symmetric(horizontal=12, vertical=7),
            border=ft.Border.all(1, U["border"]),
            content=ft.Row(
                [
                    ft.Icon(ft.Icons.DESCRIPTION, size=15, color=U["muted"]),
                    ft.Text(f"Documento: {doc_title[:42]}", size=11.5, color=U["muted"]),
                ],
                spacing=6,
            ),
        )
        left = ft.Column(
            [
                ft.Text(title, size=26, weight=ft.FontWeight.BOLD, color=U["text"]),
                ft.Text(subtitle, size=13, color=U["muted"]),
            ],
            spacing=4,
            expand=True,
        )
        return ft.Row(
            [left, ft.Container(content=pill, padding=ft.Padding.only(top=6))],
            vertical_alignment=ft.CrossAxisAlignment.START,
            spacing=12,
        )

    def build_toast(self) -> ft.Container:
        U = self.U
        assert self.toast is not None
        message, kind = self.toast
        if kind == "ok":
            color, bg, icon = U["success"], U["success_bg"], ft.Icons.CHECK_CIRCLE
        elif kind == "error":
            color, bg, icon = U["danger"], U["danger_bg"], ft.Icons.ERROR_OUTLINE
        else:
            color, bg, icon = U["primary"], self.tint(U["primary"], 0.88), ft.Icons.INFO_OUTLINE
        return ft.Container(
            bgcolor=bg,
            border_radius=12,
            padding=ft.Padding.only(left=14, right=6, top=4, bottom=4),
            border=ft.Border.all(1, color),
            content=ft.Row(
                [
                    ft.Icon(icon, color=color, size=18),
                    ft.Text(message, color=U["text"], size=12.5, expand=True),
                    self.icon_btn(ft.Icons.CLOSE, self.dismiss_toast, "Cerrar aviso", color=color, icon_size=16),
                ],
                spacing=8,
                vertical_alignment=ft.CrossAxisAlignment.CENTER,
            ),
        )

    def build_busy(self) -> ft.Container:
        U = self.U
        return ft.Container(
            bgcolor=self.tint(U["primary"], 0.88),
            border_radius=12,
            padding=ft.Padding.symmetric(horizontal=14, vertical=10),
            border=ft.Border.all(1, U["primary"]),
            content=ft.Row(
                [
                    ft.ProgressRing(width=18, height=18, stroke_width=2, color=U["primary"]),
                    ft.Text(self.busy or "", color=U["text"], size=12.5, expand=True),
                ],
                spacing=10,
                vertical_alignment=ft.CrossAxisAlignment.CENTER,
            ),
        )

    # -- estructura raíz y barra lateral -------------------------------------

    def build_root(self) -> ft.Row:
        U = self.U
        self.page.bgcolor = U["bg"]
        sidebar = self.build_sidebar()
        self._toast_host = ft.Container(
            content=self.build_toast() if self.toast is not None else None,
            visible=self.toast is not None,
        )
        page_controls = [self._toast_host] + self.build_page()
        content = ft.Container(
            expand=True,
            bgcolor=U["bg"],
            padding=ft.Padding.only(left=26, right=26, top=22, bottom=28),
            content=ft.Column(
                controls=page_controls,
                scroll=ft.ScrollMode.AUTO,
                expand=True,
                spacing=16,
            ),
        )
        return ft.Row(
            controls=[sidebar, content],
            expand=True,
            spacing=0,
            vertical_alignment=ft.CrossAxisAlignment.STRETCH,
        )

    def build_sidebar(self) -> ft.Container:
        U = self.U
        brand = ft.Row(
            [
                ft.Container(
                    width=38,
                    height=38,
                    bgcolor=U["primary"],
                    border_radius=10,
                    alignment=ft.Alignment.CENTER,
                    content=ft.Icon(ft.Icons.AUTO_STORIES, color=U["on_primary"], size=21),
                ),
                ft.Column(
                    [
                        ft.Text("DocuStudio Pro", size=16, weight=ft.FontWeight.BOLD, color=U["text"]),
                        ft.Text(APP_TAGLINE, size=10.5, color=U["muted"]),
                    ],
                    spacing=0,
                    alignment=ft.MainAxisAlignment.CENTER,
                ),
            ],
            spacing=10,
            vertical_alignment=ft.CrossAxisAlignment.CENTER,
        )

        stats = self.doc.stats()
        nav_items = [
            ("crear", "Crear", ft.Icons.AUTO_AWESOME, None),
            ("editor", "Editor", ft.Icons.EDIT_NOTE, len(self.doc.sections) or None),
            ("texto", "Texto & Anti-IA", ft.Icons.AUTO_FIX_HIGH, None),
            ("media", "Multimedia", ft.Icons.PERM_MEDIA, stats["images"] or None),
            ("excel", "Excel", ft.Icons.TABLE_CHART, len(self.doc.sheets) or None),
            ("export", "Exportar", ft.Icons.FILE_DOWNLOAD, None),
        ]
        nav_controls: list[Any] = []
        for key, label, icon, badge in nav_items:
            active = self.nav == key
            row_children: list[Any] = [
                ft.Icon(icon, color=U["primary"] if active else U["muted"], size=20),
                ft.Text(
                    label,
                    size=13.5,
                    weight=ft.FontWeight.W_600 if active else ft.FontWeight.NORMAL,
                    color=U["primary"] if active else U["text"],
                    expand=True,
                ),
            ]
            if badge:
                row_children.append(
                    ft.Container(
                        bgcolor=U["primary"] if active else U["surface_alt"],
                        border_radius=10,
                        padding=ft.Padding.symmetric(horizontal=7, vertical=2),
                        content=ft.Text(
                            str(badge),
                            size=10.5,
                            weight=ft.FontWeight.BOLD,
                            color=U["on_primary"] if active else U["muted"],
                        ),
                    )
                )
            nav_controls.append(
                ft.Container(
                    content=ft.Row(row_children, spacing=10, vertical_alignment=ft.CrossAxisAlignment.CENTER),
                    padding=ft.Padding.symmetric(horizontal=12, vertical=10),
                    border_radius=10,
                    bgcolor=self.tint(U["primary"], 0.86) if active else None,
                    on_click=lambda e, k=key: self.go(k),
                )
            )

        appearance = ft.Container(
            content=ft.Row(
                [
                    ft.Icon(ft.Icons.DARK_MODE if self.dark else ft.Icons.LIGHT_MODE, size=18, color=U["muted"]),
                    ft.Text("Modo oscuro", size=12.5, color=U["text"], expand=True),
                    ft.Switch(
                        value=self.dark,
                        on_change=self.toggle_dark,
                        active_color=U["primary"],
                        active_track_color=self.tint(U["primary"], 0.6),
                        inactive_thumb_color=U["muted"],
                        inactive_track_color=U["surface_alt"],
                    ),
                ],
                spacing=8,
                vertical_alignment=ft.CrossAxisAlignment.CENTER,
            ),
            padding=ft.Padding.symmetric(horizontal=12, vertical=2),
        )

        size_kb = privacy.session_size_bytes() / 1024.0
        privacy_card = ft.Container(
            bgcolor=U["surface_alt"],
            border_radius=12,
            padding=12,
            border=ft.Border.all(1, U["border"]),
            content=ft.Column(
                [
                    ft.Row(
                        [
                            ft.Icon(ft.Icons.SHIELD, size=15, color=U["success"]),
                            ft.Text("Privacidad local", size=12, weight=ft.FontWeight.BOLD, color=U["text"]),
                        ],
                        spacing=6,
                    ),
                    ft.Text(
                        f"Claves en RAM salvo «Recordar». Temporales: {size_kb:.0f} KB (se limpian al salir).",
                        size=10.5,
                        color=U["muted"],
                    ),
                ],
                spacing=4,
            ),
        )

        footer = ft.Column(
            [
                ft.Text(f"v{APP_VERSION} · procesamiento local", size=10, color=U["muted"]),
            ],
            spacing=2,
        )

        return ft.Container(
            width=252,
            bgcolor=U["sidebar"],
            padding=ft.Padding.only(left=16, right=16, top=20, bottom=14),
            border=ft.Border.only(right=ft.BorderSide(1, U["border"])),
            content=ft.Column(
                controls=[
                    brand,
                    ft.Container(height=4),
                    ft.Column(nav_controls, spacing=5),
                    ft.Container(expand=True),
                    ft.Container(height=1, bgcolor=U["border"]),
                    appearance,
                    privacy_card,
                    footer,
                ],
                spacing=11,
                scroll=ft.ScrollMode.AUTO,
                expand=True,
            ),
        )

    def build_page(self) -> list[Any]:
        controls: list[Any] = []
        if self.busy:
            controls.append(self.build_busy())
        if self.nav == "crear":
            controls.extend(self.build_crear())
        elif self.nav == "editor":
            controls.extend(self.build_editor())
        elif self.nav == "texto":
            controls.extend(self.build_texto())
        elif self.nav == "media":
            controls.extend(self.build_multimedia())
        elif self.nav == "excel":
            controls.extend(self.build_excel())
        elif self.nav == "export":
            controls.extend(self.build_export())
        return controls

    # -- formulario Crear -----------------------------------------------------

    def _form_set(self, key: str) -> Any:
        def handler(e: Any) -> None:
            self.form[key] = e.control.value if e.control.value is not None else ""

        return handler

    def _key_change(self, name: str) -> Any:
        def handler(e: Any) -> None:
            self.keys[name] = e.control.value or ""

        return handler

    def _key_blur(self, name: str) -> Any:
        def handler(e: Any) -> None:
            self.keys[name] = e.control.value or ""
            if self.remember_keys:
                privacy.save_remembered_keys(self.sync_keys())

        return handler

    def sync_keys(self) -> dict[str, str]:
        return {name: value.strip() for name, value in self.keys.items() if value and value.strip()}

    def on_toggle_remember(self, e: Any) -> None:
        self.remember_keys = bool(e.control.value)
        if self.remember_keys:
            ok = privacy.save_remembered_keys(self.sync_keys())
            if ok:
                self.notify("Claves guardadas en este PC. Se borrarán si desmarcas la casilla.", "ok")
            else:
                self.notify("No se pudieron guardar las claves en este PC.", "error")
        else:
            privacy.clear_remembered_keys()
            self.notify("Claves borradas de este PC. A partir de ahora solo viven en memoria.", "ok")

    def open_url(self, url: str) -> None:
        try:
            webbrowser.open(url)
        except Exception as exc:
            self.notify(f"No se pudo abrir el navegador: {str(exc)[:120]}", "error")

    def choice_tile(self, title: str, desc: str, icon: Any, selected: bool, on_click: Any, width: float = 216) -> ft.Container:
        U = self.U
        return ft.Container(
            width=width,
            padding=12,
            border_radius=12,
            bgcolor=self.tint(U["primary"], 0.90) if selected else U["surface_alt"],
            border=ft.Border.all(2 if selected else 1, U["primary"] if selected else U["border"]),
            on_click=on_click,
            content=ft.Column(
                [
                    ft.Row(
                        [
                            ft.Icon(icon, size=18, color=U["primary"] if selected else U["muted"]),
                            ft.Text(title, size=12.5, weight=ft.FontWeight.BOLD, color=U["text"], expand=True),
                        ],
                        spacing=8,
                    ),
                    ft.Text(desc, size=11, color=U["muted"], max_lines=2),
                ],
                spacing=4,
            ),
        )

    def palette_tile(self, pal: Palette, selected: bool, on_click: Any, width: float = 216) -> ft.Container:
        U = self.U
        swatches = ft.Row(
            [
                ft.Container(
                    width=24,
                    height=18,
                    bgcolor=normalize_hex(color),
                    border_radius=5,
                    border=ft.Border.all(1, U["border"]),
                )
                for color in (pal.bg, pal.primary, pal.accent, pal.surface_alt)
            ],
            spacing=4,
        )
        return ft.Container(
            width=width,
            padding=12,
            border_radius=12,
            bgcolor=self.tint(U["primary"], 0.90) if selected else U["surface_alt"],
            border=ft.Border.all(2 if selected else 1, U["primary"] if selected else U["border"]),
            on_click=on_click,
            content=ft.Column(
                [
                    swatches,
                    ft.Text(pal.name, size=12.5, weight=ft.FontWeight.BOLD, color=U["text"]),
                    ft.Text(pal.description, size=11, color=U["muted"], max_lines=2),
                ],
                spacing=4,
            ),
        )

    def derived_palette(self) -> Palette | None:
        path = self.form.get("template_path", "") or ""
        kind = self.form.get("template_kind", "") or ""
        if path and os.path.exists(path) and kind in ("pptx", "docx"):
            return palette_from_office_template(path)
        return None

    def style_tile(self, style: Any, selected: bool, on_click: Any) -> ft.Container:
        U = self.U
        pal = style.palette
        swatches = ft.Row(
            [
                ft.Container(width=18, height=12, bgcolor=normalize_hex(c), border_radius=4, border=ft.Border.all(1, U["border"]))
                for c in (pal.bg, pal.primary, pal.accent, pal.surface)
            ],
            spacing=3,
        )
        is_featured = style.key in ("informe_tecnico", "pitch_defensa")
        badge_bg = self.tint(U["primary"], 0.85) if is_featured else U["surface"]
        badge_color = U["primary"] if is_featured else U["muted"]
        return ft.Container(
            width=265,
            padding=12,
            border_radius=12,
            bgcolor=self.tint(U["primary"], 0.90) if selected else U["surface_alt"],
            border=ft.Border.all(2 if selected else 1, U["primary"] if selected else U["border"]),
            on_click=on_click,
            content=ft.Column(
                [
                    ft.Row(
                        [
                            swatches,
                            ft.Container(
                                padding=ft.Padding.symmetric(horizontal=7, vertical=2),
                                border_radius=999,
                                bgcolor=badge_bg,
                                content=ft.Text(style.badge, size=10, weight=ft.FontWeight.W_600, color=badge_color),
                            ),
                        ],
                        alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                    ),
                    ft.Text(style.name, size=12.5, weight=ft.FontWeight.BOLD, color=U["text"]),
                    ft.Text(style.description, size=11, color=U["muted"], max_lines=2, overflow=ft.TextOverflow.ELLIPSIS),
                ],
                spacing=4,
            ),
        )

    def set_output_priority(self, key: str) -> None:
        self.form["output_priority"] = key
        focus_map = {
            "pdf_slides": "presentation",
            "pdf_report": "report",
            "pptx": "presentation",
            "docx": "report",
            "pack": "pack",
        }
        self.form["focus"] = focus_map.get(key, "pack")
        self.render()

    def toggle_advanced_create(self, e: Any = None) -> None:
        self.show_advanced_create = not self.show_advanced_create
        self.render()

    async def copy_json_template(self, e: Any = None) -> None:
        tpl = ai_engine.json_template_example()
        try:
            await self.page.set_clipboard(tpl)
            self.notify("Plantilla JSON copiada al portapapeles. Pégala en el cuadro para editarla.", "ok")
        except Exception:
            self.form["universal_input"] = tpl
            self.notify("Plantilla JSON cargada directamente en el cuadro.", "info")

    async def pick_universal_file(self, e: Any = None) -> None:
        try:
            files = await self.file_picker.pick_files(
                dialog_title="Sube un archivo (.md, .txt, .json, .docx, .pdf)",
                file_type=ft.FilePickerFileType.CUSTOM,
                allowed_extensions=["md", "txt", "json", "docx", "pdf"],
                allow_multiple=False,
            )
        except Exception as exc:
            self.notify(f"No se pudo abrir el selector de archivos: {str(exc)[:140]}", "error")
            return
        if not files:
            return
        picked = files[0]
        path = getattr(picked, "path", None)
        if not path:
            self.notify("No se obtuvo la ruta del archivo seleccionado.", "error")
            return
        try:
            extracted = await asyncio.to_thread(extract_text_from_file, path)
        except InputParseError as exc:
            self.notify(str(exc), "error")
            return
        except Exception as exc:
            self.notify(f"No se pudo leer el archivo: {str(exc)[:160]}", "error")
            return
        self.form["universal_input"] = extracted
        self.notify(f"Archivo cargado localmente ({os.path.basename(path)}). Listo para generar o exportar.", "ok")

    def build_crear(self) -> list[Any]:
        U = self.U
        f = self.form
        controls: list[Any] = [
            self.page_header(
                "Crear documento",
                "Suite 100% offline: escribe apuntes, pega Markdown/JSON o sube un archivo local para generar y exportar al instante.",
            )
        ]

        # 1 · Salida prioritaria
        output_options = [
            ("pdf_slides", "PDF Diapositivas (16:9)", "Listo para proyectar", ft.Icons.SLIDESHOW),
            ("pdf_report", "PDF Informe (A4)", "Listo para entregar", ft.Icons.PICTURE_AS_PDF),
            ("pptx", "Presentación (.pptx)", "Editable sin Office", ft.Icons.CAST_FOR_EDUCATION),
            ("docx", "Informe (.docx)", "Documento Word editable", ft.Icons.DESCRIPTION),
            ("pack", "Paquete completo", "PDF + PPTX + DOCX + XLSX", ft.Icons.AUTO_STORIES),
        ]
        out_priority = f.get("output_priority", "pdf_slides")
        priority_tiles = [
            self.choice_tile(
                label,
                desc,
                icon,
                out_priority == key,
                lambda e, k=key: self.set_output_priority(k),
            )
            for key, label, desc, icon in output_options
        ]
        controls.append(
            self.card(
                ft.Column(
                    [
                        self._card_title("1", "Salida prioritaria", "Elige qué formato quieres obtener listo para usar."),
                        ft.Row(priority_tiles, wrap=True, spacing=10, run_spacing=10),
                    ],
                    spacing=10,
                )
            )
        )

        # 2 · 8 Estilos Editoriales Profesionales
        derived = self.derived_palette()
        style_tiles = [
            self.style_tile(
                st,
                derived is None and get_style(f.get("palette")).key == st.key,
                lambda e, name=st.name: self.set_form_palette(name),
            )
            for st in EDITORIAL_STYLES
        ]
        controls.append(
            self.card(
                ft.Column(
                    [
                        self._card_title("2", "Estilo editorial profesional", "8 acabados listos para proyectar o entregar sin editar en Office."),
                        ft.Row(style_tiles, wrap=True, spacing=10, run_spacing=10),
                    ],
                    spacing=10,
                )
            )
        )

        # 3 · Entrada Universal Flexible 100% Local
        universal_card = self.card(
            ft.Column(
                [
                    self._card_title(
                        "3",
                        "Contenido del documento (100% local)",
                        "Escribe a mano, pega Markdown (# título, ## sección, ```código```, |tabla|, > cita) o pega JSON.",
                    ),
                    self.text_field(
                        "Texto libre, Markdown o JSON",
                        f.get("universal_input", ""),
                        self._form_set("universal_input"),
                        hint=(
                            "Ejemplo rápido:\n"
                            "# Arquitectura del Sistema\n"
                            "## Resumen Técnico\n"
                            "- Backend offline en Python\n"
                            "```python\nprint('100% local')\n```"
                        ),
                        multiline=True,
                        min_lines=7,
                        max_lines=14,
                    ),
                    ft.Row(
                        [
                            self.btn(
                                "Subir archivo (.md/.txt/.json/.docx/.pdf)",
                                ft.Icons.UPLOAD_FILE,
                                lambda e: self.page.run_task(self.pick_universal_file),
                                "tonal",
                            ),
                            self.btn(
                                "Copiar plantilla JSON",
                                ft.Icons.COPY_ALL,
                                lambda e: self.page.run_task(self.copy_json_template),
                                "outline",
                            ),
                        ],
                        spacing=10,
                        wrap=True,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                ],
                spacing=10,
            )
        )
        controls.append(universal_card)

        # 4 · Acciones directas
        disabled = bool(self.busy)
        direct_export_banner: list[Any] = []
        if self.last_direct_export_path:
            direct_export_banner = [
                ft.Container(
                    bgcolor=self.tint(U["success"], 0.88),
                    border_radius=10,
                    padding=10,
                    border=ft.Border.all(1, U["success"]),
                    content=ft.Row(
                        [
                            ft.Icon(ft.Icons.CHECK_CIRCLE, size=18, color=U["success"]),
                            ft.Text(
                                f"Exportado: {self.last_direct_export_path}",
                                size=12,
                                color=U["text"],
                                expand=True,
                                selectable=True,
                            ),
                            self.btn("Abrir carpeta", ft.Icons.FOLDER_OPEN, self.open_last_export_folder, "outline"),
                        ],
                        spacing=8,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                )
            ]

        actions = self.card(
            ft.Column(
                [
                    ft.Row(
                        [
                            self.btn(
                                "Generar y Revisar en Editor",
                                ft.Icons.EDIT_DOCUMENT,
                                lambda e: self.page.run_task(self.generate),
                                "primary",
                                disabled=disabled,
                            ),
                            self.btn(
                                "Exportar PDF / Archivo ahora",
                                ft.Icons.DOWNLOAD_DONE,
                                lambda e: self.page.run_task(self.export_now),
                                "tonal",
                                disabled=disabled,
                            ),
                            self.btn(
                                "Vaciar todo",
                                ft.Icons.DELETE_SWEEP,
                                self.reset_all_blank,
                                "outline_danger",
                                disabled=disabled,
                            ),
                        ],
                        spacing=10,
                        wrap=True,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                    *direct_export_banner,
                ],
                spacing=10,
            ),
            bg=U["surface"],
        )
        controls.append(actions)

        # Panel plegable cerrado por defecto (campos secundarios y API keys opcionales)
        provider = f.get("provider", "manual")
        template_path = f.get("template_path", "")
        adv_children: list[Any] = []
        if self.show_advanced_create:
            tone_controls = [
                self.choice_tile(
                    TONE_LABELS[key],
                    TONE_DESCRIPTIONS[key],
                    {
                        "simple": ft.Icons.SHORT_TEXT,
                        "ejecutivo": ft.Icons.VERIFIED_USER,
                        "natural": ft.Icons.FORMAT_QUOTE,
                        "persuasivo": ft.Icons.ROCKET_LAUNCH,
                    }.get(key, ft.Icons.EDIT_NOTE),
                    f["tone"] == key,
                    lambda e, k=key: self.set_tone(k),
                )
                for key in TONES
            ]
            provider_pills = ft.Row(
                [
                    self.pill(PROVIDERS[key], provider == key, lambda e, k=key: self.set_provider(k))
                    for key in PROVIDERS
                ],
                wrap=True,
                spacing=8,
                run_spacing=8,
            )
            adv_children = [
                ft.Divider(height=1, color=U["border"]),
                ft.Row(
                    [
                        self.text_field("Autor", f["author"], self._form_set("author"), hint="Tu nombre", expand=1),
                        self.text_field("Carrera / Empresa", f["company"], self._form_set("company"), hint="Organización o asignatura", expand=1),
                        self.text_field("Cliente / Docente", f["client"], self._form_set("client"), hint="Para quién es", expand=1),
                    ],
                    spacing=12,
                ),
                ft.Row(
                    [
                        self.text_field("Título (opcional)", f["title"], self._form_set("title"), hint="Sobrescribe el título detectado", expand=1),
                        self.text_field("Tema rápido (si no pegas texto arriba)", f["topic"], self._form_set("topic"), hint="Ej.: Sistema de inventarios", expand=1),
                    ],
                    spacing=12,
                ),
                ft.Row(
                    [
                        self.text_field("Audiencia", f["audience"], self._form_set("audience"), hint="Ej.: dirección / comité", expand=1),
                        self.text_field("Objetivo", f["objective"], self._form_set("objective"), hint="Resultado esperado", expand=1),
                    ],
                    spacing=12,
                ),
                self.sub_label("Tono (para generación por tema)"),
                ft.Row(tone_controls, wrap=True, spacing=10, run_spacing=10),
                ft.Row(
                    [
                        self.btn("Cargar plantilla .pptx / .docx", ft.Icons.UPLOAD_FILE, lambda e: self.page.run_task(self.pick_template), "outline"),
                        ft.Text(
                            f"Plantilla activa: {os.path.basename(template_path)}" if template_path else "Opcional: usa colores/estilos de tu propia plantilla Office.",
                            size=11.5,
                            color=U["muted"],
                        ),
                        *(
                            [self.btn("Quitar plantilla", ft.Icons.CLOSE, self.clear_template, "text")]
                            if template_path
                            else []
                        ),
                    ],
                    spacing=10,
                    wrap=True,
                    vertical_alignment=ft.CrossAxisAlignment.CENTER,
                ),
                self.sub_label("Motor IA opcional (solo si no pegas contenido local)"),
                provider_pills,
            ]
            if provider != "manual":
                adv_children.append(
                    ft.Row(
                        [
                            self.text_field(
                                f"API Key de {PROVIDERS[provider]}",
                                self.keys.get(provider, ""),
                                self._key_change(provider),
                                hint="Solo en RAM",
                                password=True,
                                on_blur=self._key_blur(provider),
                                expand=2,
                            ),
                            self.text_field(
                                "Modelo (opcional)",
                                f.get("model", ""),
                                self._form_set("model"),
                                hint=f"Por defecto: {default_model(provider)}",
                                expand=1,
                            ),
                        ],
                        spacing=12,
                    )
                )

        controls.append(
            self.card(
                ft.Column(
                    [
                        ft.Row(
                            [
                                ft.Icon(
                                    ft.Icons.EXPAND_LESS if self.show_advanced_create else ft.Icons.EXPAND_MORE,
                                    color=U["primary"],
                                ),
                                ft.Text(
                                    "Opciones avanzadas (autor, carrera/empresa, plantilla y APIs opcionales)",
                                    size=13,
                                    weight=ft.FontWeight.W_600,
                                    color=U["text"],
                                    expand=True,
                                ),
                                self.btn(
                                    "Ocultar" if self.show_advanced_create else "Mostrar",
                                    None,
                                    self.toggle_advanced_create,
                                    "text",
                                ),
                            ],
                            vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        ),
                        *adv_children,
                    ],
                    spacing=10,
                )
            )
        )

        controls.append(self.build_result_card())
        return controls

    def _card_title(self, number: str, title: str, subtitle: str = "") -> ft.Row:
        U = self.U
        children: list[Any] = [
            ft.Container(
                width=26,
                height=26,
                bgcolor=self.tint(U["primary"], 0.84),
                border_radius=13,
                alignment=ft.Alignment.CENTER,
                content=ft.Text(number, size=12, weight=ft.FontWeight.BOLD, color=U["primary"]),
            ),
            ft.Text(title, size=15.5, weight=ft.FontWeight.BOLD, color=U["text"]),
        ]
        row = ft.Row(children, spacing=10, vertical_alignment=ft.CrossAxisAlignment.CENTER)
        if not subtitle:
            return row
        return ft.Column(
            [
                row,
                ft.Text(subtitle, size=11.5, color=U["muted"]),
            ],
            spacing=2,
        )

    def set_focus(self, key: str) -> None:
        self.form["focus"] = key
        self.render()

    def set_tone(self, key: str) -> None:
        self.form["tone"] = key
        self.render()

    def set_provider(self, key: str) -> None:
        self.form["provider"] = key
        self.render()

    def set_form_palette(self, name: str) -> None:
        self.form["palette"] = name
        # Elegir paleta explícita libera la paleta de la plantilla
        self.form["template_path"] = ""
        self.form["template_kind"] = ""
        self.render()

    def fill_demo(self, e: Any = None) -> None:
        keep_provider = self.form.get("provider", "manual")
        keep_model = self.form.get("model", "")
        self.form = dict(DEMO_FORM)
        self.form["provider"] = keep_provider
        self.form["model"] = keep_model
        self.notify("Brief de ejemplo cargado. Pulsa «Generar documento».", "info")

    def clear_template(self, e: Any = None) -> None:
        self.form["template_path"] = ""
        self.form["template_kind"] = ""
        self.notify("Plantilla quitada. Se usará la paleta seleccionada.", "info")

    async def pick_template(self, e: Any = None) -> None:
        try:
            files = await self.file_picker.pick_files(
                dialog_title="Elige tu plantilla de PowerPoint o Word",
                file_type=ft.FilePickerFileType.CUSTOM,
                allowed_extensions=["pptx", "docx"],
                allow_multiple=False,
            )
        except Exception as exc:
            self.notify(f"No se pudo abrir el selector de archivos: {str(exc)[:140]}", "error")
            return
        if not files:
            return
        path = getattr(files[0], "path", None)
        if not path:
            self.notify("No se recibió la ruta de la plantilla.", "error")
            return
        kind = template_kind_from_path(path)
        if not kind:
            self.notify("Formato no soportado. Usa una plantilla .pptx o .docx.", "error")
            return
        if not os.path.exists(path):
            self.notify("La plantilla seleccionada ya no existe.", "error")
            return
        self.form["template_path"] = path
        self.form["template_kind"] = kind
        if kind == "pptx" and palette_from_office_template(path) is None:
            from core.palettes import palette_from_office_template as _pf

            # Puede ser un pptx sin tema legible: se usa igualmente para estilos.
            self.notify("Plantilla cargada. No se pudo leer su tema: se usará la paleta elegida.", "info", render=False)
        if self.derived_palette() is not None:
            self.notify(f"Plantilla cargada: {os.path.basename(path)}. Paleta derivada de su tema.", "ok")
        else:
            self.notify(f"Plantilla cargada: {os.path.basename(path)}.", "ok")

    def build_result_card(self) -> ft.Container:
        U = self.U
        doc = self.doc
        st = doc.stats()
        pal = self.palette
        chips = [
            self.stat_chip(st["sections"], "secciones"),
            self.stat_chip(st["sheets"], "hojas"),
            self.stat_chip(st["images"], "imágenes"),
            self.stat_chip(st["tables"], "tablas"),
            self.stat_chip(st["charts"], "gráficos"),
        ]
        children: list[Any] = [
            ft.Row(
                [
                    ft.Text("Documento actual", size=15.5, weight=ft.FontWeight.BOLD, color=U["text"], expand=True),
                    self.btn("Ir al Editor", ft.Icons.ARROW_FORWARD, lambda e: self.go("editor"), "text"),
                ],
                vertical_alignment=ft.CrossAxisAlignment.CENTER,
            ),
            ft.Text(doc.title, size=17, weight=ft.FontWeight.BOLD, color=U["text"]),
        ]
        if doc.subtitle:
            children.append(ft.Text(doc.subtitle, size=12.5, color=U["muted"]))
        children.append(ft.Row(chips, wrap=True, spacing=8, run_spacing=8))
        meta_bits = [f"Paleta: {pal.name}", f"Enfoque: {FOCUS_LABELS.get(doc.focus, doc.focus)}", f"Tono: {TONE_LABELS.get(doc.tone, doc.tone)}"]
        if doc.template_path:
            meta_bits.append(f"Plantilla: {os.path.basename(doc.template_path)}")
        children.append(ft.Text("  ·  ".join(meta_bits), size=11.5, color=U["muted"]))
        if doc.filter_log:
            children.append(
                ft.Container(
                    bgcolor=U["surface_alt"],
                    border_radius=10,
                    padding=10,
                    content=ft.Column(
                        [ft.Text(f"Filtro Anti-IA aplicó {len(doc.filter_log)} ajustes:", size=11.5, weight=ft.FontWeight.W_600, color=U["text"])]
                        + [ft.Text(f"• {line}", size=11, color=U["muted"], max_lines=2) for line in doc.filter_log[:3]],
                        spacing=2,
                    ),
                )
            )
        else:
            children.append(ft.Text("Filtro Anti-IA: sin cambios necesarios.", size=11.5, color=U["success"]))
        return self.card(ft.Column(children, spacing=8))

    async def _build_doc_from_form(self, blank: bool = False) -> DocumentModel | None:
        brief = self.form_brief()
        raw_input = (self.form.get("universal_input") or "").strip()
        if not raw_input and not brief.topic.strip():
            self.notify("Escribe contenido, pega Markdown/JSON, sube un archivo o indica un tema en Opciones avanzadas.", "error")
            return None
        provider = "manual" if (blank or raw_input) else self.form.get("provider", "manual")
        key = self.keys.get(provider, "")
        if blank:
            self.busy = "Creando versión en blanco..."
        elif raw_input:
            self.busy = "Procesando entrada local..."
        elif provider == "manual":
            self.busy = "Montando el documento..."
        else:
            self.busy = f"Generando con {PROVIDERS.get(provider, 'IA')}..."
        self.toast = None
        self.render()
        await asyncio.sleep(0.05)
        try:
            if blank:
                doc = await asyncio.to_thread(ai_engine.create_blank_document, brief)
            elif raw_input:
                doc = await asyncio.to_thread(ai_engine.generate_from_input, raw_input, brief)
            else:
                doc = await asyncio.to_thread(
                    ai_engine.generate,
                    brief,
                    provider=provider,
                    api_key=key,
                    model=self.form.get("model", ""),
                )
        except AIEngineError as exc:
            self.busy = None
            self.notify(str(exc), "error")
            return None
        except Exception as exc:
            self.busy = None
            self.notify(f"No se pudo generar el documento: {str(exc)[:220]}", "error")
            return None
        self.busy = None
        self.set_document(doc)
        return doc

    async def generate(self, blank: bool = False) -> None:
        if self.busy:
            return
        doc = await self._build_doc_from_form(blank=blank)
        if doc is None:
            return
        self.nav = "editor"
        stats = self.doc.stats()
        msg = f"Documento listo: {stats['sections']} secciones · {stats['sheets']} hojas."
        if self.doc.filter_log:
            n = len(self.doc.filter_log)
            msg += f" El filtro Anti-IA ajustó {n} {'frase' if n == 1 else 'frases'}."
        self.notify(msg, "ok")

    async def export_now(self, e: Any = None) -> None:
        if self.busy:
            return
        raw_input = (self.form.get("universal_input") or "").strip()
        if raw_input or self.form.get("topic", "").strip():
            doc = await self._build_doc_from_form(blank=False)
            if doc is None:
                return
        out_dir = Path.home() / "Documents" / "DocuStudioPro"
        out_dir.mkdir(parents=True, exist_ok=True)
        priority = self.form.get("output_priority", "pdf_slides")
        targets = ["pdf_slides", "pdf_report", "pptx", "docx"] if priority == "pack" else [priority]
        last_out = ""
        for fmt in targets:
            if fmt not in EXPORT_FORMATS:
                continue
            meta = EXPORT_FORMATS[fmt]
            fname = export_filename(self.doc, meta["ext"], meta["suffix"])
            dest = str(out_dir / fname)
            ok = await self.export_to(fmt, dest, notify=False)
            if ok:
                last_out = dest
        if last_out:
            self.last_direct_export_path = last_out
            self.notify(f"Exportación directa lista en: {last_out}", "ok")

    # -- Editor visual --------------------------------------------------------

    def _doc_set(self, attr: str) -> Any:
        def handler(e: Any) -> None:
            setattr(self.doc, attr, e.control.value or "")

        return handler

    def _rerender_handler(self, e: Any = None) -> None:
        self.render()

    def reset_all_blank(self, e: Any = None) -> None:
        self.form = dict(EMPTY_FORM)
        self.set_document(DocumentModel(title="Documento sin título", palette=self.form["palette"], focus=self.form["focus"]))
        self.notify("Formulario y documento vaciados.", "info")

    def run_anti_ia(self, e: Any = None) -> None:
        if self.busy:
            return
        changes = ai_engine.apply_anti_ia(self.doc)
        self.doc.filter_log = list(changes)
        self.chart_cache.clear()
        if changes:
            self.notify(f"Filtro Anti-IA: {anti_ia.summarize_changes(changes)}.", "ok")
        else:
            self.notify("Filtro Anti-IA: sin cambios, el texto ya cumplía las reglas.", "info")

    def on_editor_palette(self, e: Any) -> None:
        name = e.control.value or ""
        if not name:
            return
        self.doc.palette = name
        removed = False
        if self.doc.template_path and (self.doc.template_kind == "pptx" or self.doc.template_path.lower().endswith(".pptx")):
            self.doc.template_path = ""
            self.doc.template_kind = ""
            removed = True
        self.chart_cache.clear()
        if removed:
            self.notify(f"Paleta «{name}» aplicada. Se quitó la plantilla para usar esta paleta.", "ok")
        else:
            self.notify(f"Paleta «{name}» aplicada al documento.", "ok")

    def clear_editor_template(self, e: Any = None) -> None:
        self.doc.template_path = ""
        self.doc.template_kind = ""
        self.chart_cache.clear()
        self.notify("Plantilla quitada. El documento usará la paleta seleccionada.", "info")

    def clear_all_sections(self, e: Any = None) -> None:
        if not self.doc.sections:
            return
        self.doc.sections.clear()
        self.expanded.clear()
        self.media_target = ""
        self.notify("Todas las secciones fueron eliminadas.", "info")

    def build_editor(self) -> list[Any]:
        U = self.U
        doc = self.doc
        pal = self.palette
        controls: list[Any] = [
            self.page_header(
                "Editor visual",
                "Ajusta textos, viñetas, orden, diseño e imágenes. Lo que cambies aquí se aplica a todos los formatos.",
            )
        ]

        toolbar_items: list[Any] = [
            self.btn("Añadir sección", ft.Icons.ADD, self.open_add_section_dialog, "primary", disabled=bool(self.busy)),
            self.btn("Aplicar filtro Anti-IA", ft.Icons.AUTO_FIX_HIGH, self.run_anti_ia, "tonal", disabled=bool(self.busy)),
            self.btn("Vaciar secciones", ft.Icons.DELETE_SWEEP, self.clear_all_sections, "outline_danger", disabled=bool(self.busy) or not doc.sections),
            self.dropdown(
                "Estilo editorial",
                [(s.name, s.name) for s in EDITORIAL_STYLES] + [(p.name, p.name) for p in PALETTES],
                get_palette(doc.palette).name,
                self.on_editor_palette,
                width=260,
            ),
        ]
        toolbar_children: list[Any] = [
            ft.Row(toolbar_items, wrap=True, spacing=10, run_spacing=10, vertical_alignment=ft.CrossAxisAlignment.CENTER)
        ]
        if doc.template_path:
            toolbar_children.append(
                ft.Row(
                    [
                        ft.Icon(ft.Icons.ATTACH_FILE, size=16, color=U["primary"]),
                        ft.Text(
                            f"Plantilla activa: {os.path.basename(doc.template_path)} · paleta usada: {pal.name}",
                            size=11.5,
                            color=U["muted"],
                            expand=True,
                        ),
                        self.btn("Quitar plantilla", ft.Icons.CLOSE, self.clear_editor_template, "text"),
                    ],
                    spacing=8,
                    vertical_alignment=ft.CrossAxisAlignment.CENTER,
                )
            )
        if doc.filter_log:
            shown = "; ".join(doc.filter_log[:3])
            extra = "…" if len(doc.filter_log) > 3 else ""
            toolbar_children.append(
                ft.Text(
                    f"Última pasada del filtro Anti-IA ({len(doc.filter_log)} ajustes): {shown}{extra}",
                    size=11,
                    color=U["muted"],
                    max_lines=2,
                    overflow=ft.TextOverflow.ELLIPSIS,
                )
            )
        controls.append(self.card(ft.Column(toolbar_children, spacing=10), padding=14))

        # Estado Anti-IA
        issues = anti_ia.audit_document(doc)
        if issues:
            issue_lines = "\n".join(f"• {line}" for line in issues[:6])
            if len(issues) > 6:
                issue_lines += f"\n… y {len(issues) - 6} más"
            anti_card = self.card(
                ft.Column(
                    [
                        ft.Row(
                            [
                                ft.Icon(ft.Icons.WARNING_AMBER, size=20, color=U["warning"]),
                                ft.Text(
                                    f"Filtro Anti-IA: {len(issues)} puntos a revisar",
                                    size=13.5,
                                    weight=ft.FontWeight.BOLD,
                                    color=U["text"],
                                    expand=True,
                                ),
                                self.btn("Corregir automáticamente", ft.Icons.AUTO_FIX_HIGH, self.run_anti_ia, "tonal", disabled=bool(self.busy)),
                            ],
                            spacing=8,
                            vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        ),
                        ft.Text(issue_lines, size=11.5, color=U["text"]),
                    ],
                    spacing=6,
                ),
                padding=14,
                bg=U["warning_bg"],
                border_color=U["warning"],
            )
        else:
            anti_card = self.card(
                ft.Row(
                    [
                        ft.Icon(ft.Icons.CHECK_CIRCLE, size=18, color=U["success"]),
                        ft.Text(
                            "Anti-IA: texto limpio · una idea por sección · máx. 3 viñetas de 8 palabras.",
                            size=12,
                            color=U["text"],
                            expand=True,
                        ),
                    ],
                    spacing=8,
                    vertical_alignment=ft.CrossAxisAlignment.CENTER,
                ),
                padding=12,
                bg=U["success_bg"],
                border_color=U["border"],
            )
        controls.append(anti_card)

        # Datos del documento
        meta_card = self.card(
            ft.Column(
                [
                    ft.Text("Datos del documento", size=15.5, weight=ft.FontWeight.BOLD, color=U["text"]),
                    ft.Row(
                        [
                            self.text_field("Título del documento", doc.title, self._doc_set("title"), expand=1),
                            self.text_field("Subtítulo", doc.subtitle, self._doc_set("subtitle"), expand=1),
                        ],
                        spacing=12,
                    ),
                    ft.Row(
                        [
                            self.text_field("Autor", doc.author, self._doc_set("author"), expand=1),
                            self.text_field("Empresa", doc.company, self._doc_set("company"), expand=1),
                            self.text_field("Fecha", doc.date, self._doc_set("date"), expand=1),
                            self.text_field("Cliente", doc.client, self._doc_set("client"), expand=1),
                        ],
                        spacing=12,
                    ),
                ],
                spacing=10,
            )
        )
        controls.append(meta_card)

        # Hojas Excel
        if doc.sheets:
            names = ", ".join(f"«{s.name}»" for s in doc.sheets)
            controls.append(
                self.card(
                    ft.Row(
                        [
                            ft.Icon(ft.Icons.TABLE_CHART, size=18, color=U["primary"]),
                            ft.Text(
                                f"Este documento incluye {len(doc.sheets)} hoja(s) de Excel: {names}. Edita celdas, fórmulas y gráficos en la pestaña Excel.",
                                size=12,
                                color=U["text"],
                                expand=True,
                            ),
                            self.btn("Editar en Excel", ft.Icons.ARROW_FORWARD, lambda e: self.go("excel"), "text"),
                        ],
                        spacing=8,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                    padding=12,
                    bg=U["surface_alt"],
                )
            )

        # Lista de secciones
        controls.append(
            ft.Row(
                [
                    ft.Text("Secciones", size=18, weight=ft.FontWeight.BOLD, color=U["text"]),
                    ft.Text(f"{len(doc.sections)} en total · ordenadas como se exportan", size=12, color=U["muted"]),
                ],
                spacing=10,
                vertical_alignment=ft.CrossAxisAlignment.CENTER,
            )
        )
        if not doc.sections:
            controls.append(
                self.card(
                    ft.Column(
                        [
                            ft.Icon(ft.Icons.NOTE_ADD, size=36, color=U["muted"]),
                            ft.Text("Este documento no tiene secciones todavía.", size=14, weight=ft.FontWeight.W_600, color=U["text"]),
                            ft.Text(
                                "Añade una sección para empezar a escribir o genera un documento desde la pestaña Crear.",
                                size=12,
                                color=U["muted"],
                            ),
                            self.btn("Añadir primera sección", ft.Icons.ADD, self.open_add_section_dialog, "primary"),
                        ],
                        horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                        spacing=8,
                    ),
                    padding=28,
                )
            )
        else:
            for idx, section in enumerate(doc.sections):
                controls.append(self._section_card(idx, section))
            controls.append(
                ft.Row(
                    [
                        self.btn("Añadir sección", ft.Icons.ADD, self.open_add_section_dialog, "outline"),
                    ]
                )
            )
        return controls

    def toggle_expanded(self, section_id: str) -> None:
        if section_id in self.expanded:
            self.expanded.discard(section_id)
            expanded = False
        else:
            self.expanded.add(section_id)
            expanded = True
        refs = self._section_ui.get(section_id)
        if refs is not None:
            body_wrap, chevron, card_ctl = refs
            if expanded and not body_wrap.controls:
                sec = next((s for s in self.doc.sections if s.id == section_id), None)
                if sec is not None:
                    body_wrap.controls = [
                        ft.Container(height=1, bgcolor=self.U["border"]),
                        self._section_body(sec),
                    ]
            body_wrap.visible = expanded
            chevron.icon = ft.Icons.EXPAND_LESS if expanded else ft.Icons.EXPAND_MORE
            chevron.tooltip = "Plegar" if expanded else "Desplegar"
            try:
                card_ctl.update()
                return
            except Exception:
                pass
        self.render()

    def move_section(self, idx: int, delta: int) -> None:
        target = idx + delta
        if 0 <= idx < len(self.doc.sections) and 0 <= target < len(self.doc.sections):
            sections = self.doc.sections
            sections[idx], sections[target] = sections[target], sections[idx]
            self.render()

    def duplicate_section(self, section: Section) -> None:
        for i, current in enumerate(self.doc.sections):
            if current is section:
                clone = section.copy()
                self.doc.sections.insert(i + 1, clone)
                self.expanded.add(clone.id)
                self.notify("Sección duplicada. Cambia el título para distinguirla.", "ok")
                return

    def delete_section(self, section: Section) -> None:
        for i, current in enumerate(self.doc.sections):
            if current is section:
                self.doc.sections.pop(i)
                self.expanded.discard(section.id)
                break
        targets = self.target_sections()
        valid_ids = {s.id for s in targets}
        if self.media_target not in valid_ids:
            self.media_target = targets[0].id if targets else ""
        self.notify("Sección eliminada.", "info")

    def _set_bullets(self, section: Section, text: str) -> None:
        section.bullets = [line.strip() for line in (text or "").splitlines() if line.strip()]

    def open_add_section_dialog(self, e: Any = None) -> None:
        U = self.U

        def choose(kind: str) -> Any:
            def handler(ev: Any) -> None:
                try:
                    self.page.pop_dialog()
                except Exception:
                    pass
                self.add_section_of_kind(kind)

            return handler

        options = [
            ("content", "Contenido", "Texto con viñetas o párrafo", ft.Icons.EDIT_NOTE),
            ("metrics", "Métricas", "Tarjetas con cifras clave", ft.Icons.BAR_CHART),
            ("table", "Tabla", "Datos comparativos", ft.Icons.TABLE_CHART),
            ("chart", "Gráfico", "Barras, líneas, circular o anillos", ft.Icons.INSERT_CHART),
            ("quote", "Cita", "Frase destacada con autor", ft.Icons.FORMAT_QUOTE),
            ("closing", "Cierre", "Llamada a la acción y próximos pasos", ft.Icons.CHECKLIST),
        ]
        tiles = [
            self.choice_tile(title, desc, icon, False, choose(kind), width=240)
            for kind, title, desc, icon in options
        ]
        dialog = ft.AlertDialog(
            modal=True,
            bgcolor=U["surface"],
            title=ft.Text("Añadir sección", size=18, weight=ft.FontWeight.BOLD, color=U["text"]),
            content=ft.Container(
                width=520,
                content=ft.Column(
                    [
                        ft.Text("Elige el tipo de sección. Se inserta antes del cierre (o al final).", size=12.5, color=U["muted"]),
                        ft.Row(tiles, wrap=True, spacing=10, run_spacing=10),
                    ],
                    spacing=12,
                    tight=True,
                ),
            ),
            actions=[
                ft.TextButton(
                    content="Cancelar",
                    on_click=lambda ev: self.page.pop_dialog(),
                    style=ft.ButtonStyle(color=U["muted"]),
                )
            ],
        )
        self.page.show_dialog(dialog)

    def add_section_of_kind(self, kind: str) -> None:
        if kind == "content":
            section = Section(
                kind="content",
                title="Nueva sección",
                bullets=["Primera idea clave", "Segunda idea de apoyo"],
                callout="Idea que debe quedar clara.",
            )
        elif kind == "metrics":
            section = Section(
                kind="metrics",
                title="Cifras que importan",
                metrics=default_metrics(),
                callout="Lo que estos números significan para la decisión.",
            )
        elif kind == "table":
            section = Section(kind="table", layout="table", title="Comparativa de escenarios", table=default_table())
        elif kind == "chart":
            section = Section(
                kind="chart",
                layout="chart",
                title="Evolución prevista",
                chart=default_chart("Ingresos por trimestre"),
                callout="El crecimiento se concentra en el segundo semestre.",
            )
        elif kind == "quote":
            section = Section(kind="quote", title="Aquí va la frase que resume el mensaje", subtitle="Autor · Cargo")
        else:
            section = Section(
                kind="closing",
                title="Siguientes pasos",
                subtitle="Lo que necesitamos cerrar hoy",
                bullets=["Validar el alcance el lunes", "Arrancar el piloto en dos semanas", "Revisar resultados a los 30 días"],
                callout="La decisión que necesitamos hoy.",
            )
        section = section.normalized()
        insert_at = len(self.doc.sections)
        for i, current in enumerate(self.doc.sections):
            if current.kind == "closing":
                insert_at = i
                break
        self.doc.sections.insert(insert_at, section)
        self.expanded.add(section.id)
        if not self.media_target and section.kind in ("content", "metrics", "table", "chart"):
            self.media_target = section.id
        self.notify(f"Sección «{KIND_LABELS.get(section.kind, section.kind)}» añadida.", "ok")

    def change_kind(self, section: Section, kind: str) -> None:
        if kind not in KIND_LABELS:
            return
        section.kind = kind
        section.layout = "auto"
        if kind == "table" and section.table is None:
            section.table = default_table()
        if kind == "chart" and section.chart is None:
            section.chart = default_chart(section.title)
        if kind == "metrics" and not section.metrics:
            section.metrics = default_metrics()
        self.render()

    def change_layout(self, section: Section, layout: str) -> None:
        if layout in LAYOUT_LABELS:
            section.layout = layout
            self.render()

    def _section_card(self, idx: int, section: Section) -> ft.Container:
        U = self.U
        expanded = section.id in self.expanded
        kind_label = KIND_LABELS.get(section.kind, section.kind)
        title_preview = section.title or "(Sin título)"
        header_children: list[Any] = [
            ft.Container(
                width=30,
                height=30,
                bgcolor=self.tint(U["primary"], 0.84),
                border_radius=15,
                alignment=ft.Alignment.CENTER,
                content=ft.Text(f"{idx + 1:02d}", size=11, weight=ft.FontWeight.BOLD, color=U["primary"]),
            ),
            ft.Container(
                bgcolor=U["surface_alt"],
                border_radius=6,
                padding=ft.Padding.symmetric(horizontal=8, vertical=3),
                content=ft.Text(kind_label, size=10.5, weight=ft.FontWeight.W_600, color=U["muted"]),
            ),
            ft.Text(
                title_preview,
                size=14,
                weight=ft.FontWeight.W_600,
                color=U["text"],
                expand=True,
                max_lines=1,
                overflow=ft.TextOverflow.ELLIPSIS,
            ),
        ]
        if section.image:
            header_children.append(ft.Icon(ft.Icons.IMAGE, size=17, color=U["accent"]))
        if section.chart is not None and section.kind in ("chart", "content"):
            header_children.append(ft.Icon(ft.Icons.INSERT_CHART, size=17, color=U["muted"]))
        if section.table is not None and section.kind in ("table", "content"):
            header_children.append(ft.Icon(ft.Icons.TABLE_CHART, size=17, color=U["muted"]))

        chevron_btn = self.icon_btn(
            ft.Icons.EXPAND_LESS if expanded else ft.Icons.EXPAND_MORE,
            lambda e, sid=section.id: self.toggle_expanded(sid),
            "Plegar" if expanded else "Desplegar",
            color=U["primary"],
            icon_size=20,
        )
        actions: list[Any] = [
            self.icon_btn(ft.Icons.ARROW_UPWARD, lambda e, i=idx: self.move_section(i, -1), "Subir sección", disabled=idx == 0, icon_size=18),
            self.icon_btn(
                ft.Icons.ARROW_DOWNWARD,
                lambda e, i=idx: self.move_section(i, 1),
                "Bajar sección",
                disabled=idx == len(self.doc.sections) - 1,
                icon_size=18,
            ),
            self.icon_btn(ft.Icons.COPY, lambda e, s=section: self.duplicate_section(s), "Duplicar sección", icon_size=18),
            chevron_btn,
            self.icon_btn(ft.Icons.DELETE_OUTLINE, lambda e, s=section: self.delete_section(s), "Eliminar sección", color=U["danger"], icon_size=18),
        ]
        header = ft.Row(header_children + actions, spacing=6, vertical_alignment=ft.CrossAxisAlignment.CENTER)
        body_controls: list[Any] = (
            [ft.Container(height=1, bgcolor=U["border"]), self._section_body(section)] if expanded else []
        )
        body_wrap = ft.Column(body_controls, spacing=12, visible=expanded)
        card_ctl = self.card(ft.Column([header, body_wrap], spacing=12), padding=16)
        self._section_ui[section.id] = (body_wrap, chevron_btn, card_ctl)
        return card_ctl

    def _section_body(self, section: Section) -> ft.Column:
        U = self.U
        children: list[Any] = []
        children.append(
            ft.Row(
                [
                    self.text_field(
                        "Título",
                        section.title,
                        lambda e, s=section: setattr(s, "title", e.control.value or ""),
                        expand=3,
                    ),
                    self.text_field(
                        "Subtítulo / antetítulo",
                        section.subtitle,
                        lambda e, s=section: setattr(s, "subtitle", e.control.value or ""),
                        expand=2,
                    ),
                ],
                spacing=10,
            )
        )
        kind_opts = [(k, KIND_LABELS[k]) for k in KIND_LABELS]
        layout_opts = [(k, LAYOUT_LABELS[k]) for k in LAYOUT_LABELS]
        children.append(
            ft.Row(
                [
                    self.dropdown("Tipo de sección", kind_opts, section.kind, lambda e, s=section: self.change_kind(s, e.control.value), width=190),
                    self.dropdown("Diseño", layout_opts, section.layout, lambda e, s=section: self.change_layout(s, e.control.value), width=250),
                ],
                spacing=10,
                wrap=True,
            )
        )
        kind = section.kind
        if kind == "cover":
            children.append(
                ft.Container(
                    bgcolor=U["surface_alt"],
                    border_radius=10,
                    padding=10,
                    content=ft.Text(
                        "La portada usa el título, el subtítulo y los datos del documento (autor, empresa, cliente y fecha) que editas arriba. "
                        "El diseño de portada es automático en todos los formatos.",
                        size=11.5,
                        color=U["muted"],
                    ),
                )
            )
        elif kind == "quote":
            children.append(
                ft.Container(
                    bgcolor=U["surface_alt"],
                    border_radius=10,
                    padding=10,
                    content=ft.Text(
                        "En una cita, el «Título» es la frase destacada y el «Subtítulo» es el autor o cargo.",
                        size=11.5,
                        color=U["muted"],
                    ),
                )
            )
        elif kind == "closing":
            children.append(
                self.text_field(
                    "Pasos siguientes (una por línea · máx. 3)",
                    "\n".join(section.bullets),
                    lambda e, s=section: self._set_bullets(s, e.control.value),
                    multiline=True,
                    min_lines=2,
                    max_lines=4,
                    hint="Cada paso se convierte en una tarjeta numerada en la diapositiva de cierre.",
                )
            )
            children.append(
                self.text_field(
                    "Llamada a la acción (recuadro)",
                    section.callout,
                    lambda e, s=section: setattr(s, "callout", e.control.value or ""),
                    hint="La decisión concreta que pides hoy",
                )
            )
            children.append(
                self.text_field(
                    "Texto de cierre",
                    section.body,
                    lambda e, s=section: setattr(s, "body", e.control.value or ""),
                    multiline=True,
                    min_lines=2,
                    max_lines=4,
                )
            )
            children.append(
                self.text_field(
                    "Notas del orador",
                    section.notes,
                    lambda e, s=section: setattr(s, "notes", e.control.value or ""),
                    multiline=True,
                    min_lines=2,
                    max_lines=4,
                    hint="Solo se ven en el .pptx (notas) y en la vista de ponente.",
                )
            )
        else:
            children.append(
                self.text_field(
                    "Viñetas (una por línea · máx. 3 · 8 palabras cada una)",
                    "\n".join(section.bullets),
                    lambda e, s=section: self._set_bullets(s, e.control.value),
                    multiline=True,
                    min_lines=2,
                    max_lines=5,
                    hint="Una idea por línea. Si el texto es largo, pásalo al cuerpo o a las notas.",
                )
            )
            children.append(
                self.text_field(
                    "Texto de apoyo / cuerpo",
                    section.body,
                    lambda e, s=section: setattr(s, "body", e.control.value or ""),
                    multiline=True,
                    min_lines=2,
                    max_lines=6,
                    hint="Párrafos separados por saltos de línea. En Word/PDF va completo; en diapositivas se resume.",
                )
            )
            children.append(
                ft.Row(
                    [
                        self.text_field(
                            "Idea clave (recuadro)",
                            section.callout,
                            lambda e, s=section: setattr(s, "callout", e.control.value or ""),
                            expand=1,
                        ),
                        self.text_field(
                            "Notas del orador",
                            section.notes,
                            lambda e, s=section: setattr(s, "notes", e.control.value or ""),
                            multiline=True,
                            min_lines=2,
                            max_lines=3,
                            expand=1,
                            hint="Se guardan como notas en el .pptx",
                        ),
                    ],
                    spacing=10,
                )
            )
            children.append(self._image_block(section))
            if section.metrics or kind == "metrics":
                children.append(self._metrics_editor(section))
            if section.table is not None and kind in ("content", "table"):
                children.append(self._table_editor(section))
            if section.chart is not None and kind in ("content", "chart"):
                children.append(self._chart_editor(section))
        return ft.Column(children, spacing=10)

    # -- imagen de sección ------------------------------------------------------

    def preview_uri(self, path: str | None) -> str:
        if not path or not os.path.exists(path):
            return ""
        cached = self.preview_cache.get(path)
        if cached is None:
            cached = media_extractor.make_preview_data_uri(path)
            self.preview_cache[path] = cached
        return cached

    def _image_block(self, section: Section) -> ft.Row:
        U = self.U
        if section.image and os.path.exists(section.image):
            uri = self.preview_uri(section.image)
            if uri:
                preview: Any = ft.Image(src=uri, width=160, height=100, fit=ft.BoxFit.COVER, border_radius=8)
            else:
                preview = ft.Container(
                    width=160,
                    height=100,
                    bgcolor=U["surface_alt"],
                    border_radius=8,
                    alignment=ft.Alignment.CENTER,
                    content=ft.Icon(ft.Icons.BROKEN_IMAGE, color=U["muted"]),
                )
            left = ft.Column(
                [
                    preview,
                    ft.Row(
                        [
                            self.btn("Cambiar", ft.Icons.ADD_PHOTO_ALTERNATE, lambda e, s=section: self.page.run_task(self.pick_section_image, s), "outline"),
                            self.btn("Quitar", ft.Icons.DELETE_OUTLINE, lambda e, s=section: self.remove_section_image(s), "text"),
                        ],
                        spacing=4,
                    ),
                ],
                spacing=6,
                horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                width=190,
            )
            right = ft.Column(
                [
                    self.sub_label("Imagen de la sección"),
                    self.text_field(
                        "Pie de imagen (opcional)",
                        section.image_caption,
                        lambda e, s=section: setattr(s, "image_caption", e.control.value or ""),
                        hint="Descripción breve que aparece bajo la imagen",
                    ),
                    ft.Text(
                        "Diseño actual: " + LAYOUT_LABELS.get(section.layout, section.layout) + ". "
                        "Con «Automático» la imagen se coloca a la derecha si la sección no tiene tabla, gráfico ni métricas.",
                        size=11,
                        color=U["muted"],
                    ),
                ],
                spacing=8,
                expand=True,
            )
            return ft.Row([left, right], spacing=14, vertical_alignment=ft.CrossAxisAlignment.START)

        placeholder = ft.Container(
            width=160,
            height=110,
            bgcolor=U["surface_alt"],
            border_radius=10,
            border=ft.Border.all(1, U["border"]),
            alignment=ft.Alignment.CENTER,
            content=ft.Column(
                [
                    ft.Icon(ft.Icons.IMAGE, size=24, color=U["muted"]),
                    ft.Text("Sin imagen", size=11, color=U["muted"]),
                ],
                horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                spacing=2,
                alignment=ft.MainAxisAlignment.CENTER,
            ),
        )
        right = ft.Column(
            [
                self.sub_label("Imagen de la sección"),
                ft.Text(
                    "Añade una imagen local o insértala desde Multimedia (extraer, fotos web o Mermaid). "
                    "Se normaliza y se guarda solo en la carpeta temporal de la sesión.",
                    size=11.5,
                    color=U["muted"],
                ),
                ft.Row(
                    [
                        self.btn("Añadir imagen", ft.Icons.ADD_PHOTO_ALTERNATE, lambda e, s=section: self.page.run_task(self.pick_section_image, s), "tonal"),
                        self.btn("Buscar en Multimedia", ft.Icons.PERM_MEDIA, lambda e, sid=section.id: self.open_media_for(sid), "text"),
                    ],
                    spacing=6,
                    wrap=True,
                ),
            ],
            spacing=6,
            expand=True,
        )
        return ft.Row([placeholder, right], spacing=14, vertical_alignment=ft.CrossAxisAlignment.START)

    def open_media_for(self, section_id: str) -> None:
        self.media_target = section_id
        self.nav = "media"
        self.toast = None
        self.render()

    async def pick_section_image(self, section: Section) -> None:
        try:
            files = await self.file_picker.pick_files(
                dialog_title="Elegir imagen",
                file_type=ft.FilePickerFileType.CUSTOM,
                allowed_extensions=["png", "jpg", "jpeg", "webp", "bmp", "gif"],
                allow_multiple=False,
            )
        except Exception as exc:
            self.notify(f"No se pudo abrir el selector de archivos: {str(exc)[:140]}", "error")
            return
        if not files:
            return
        src = getattr(files[0], "path", None)
        if not src:
            self.notify("No se recibió la ruta de la imagen.", "error")
            return
        try:
            path = await asyncio.to_thread(media_extractor.import_local_image, src, self.session_dir)
        except MediaError as exc:
            self.notify(str(exc), "error")
            return
        except Exception as exc:
            self.notify(f"No se pudo importar la imagen: {str(exc)[:160]}", "error")
            return
        section.image = path
        self.notify(f"Imagen añadida a «{section.title or 'Sin título'}». Se ajusta sola al diseño.", "ok")

    def remove_section_image(self, section: Section) -> None:
        section.image = None
        section.image_caption = ""
        self.notify("Imagen quitada de la sección.", "info")

    # -- métricas ---------------------------------------------------------------

    def _metrics_editor(self, section: Section) -> ft.Column:
        U = self.U
        rows: list[Any] = []
        for idx, metric in enumerate(section.metrics):
            def on_value(e: Any, i: int = idx, s: Section = section) -> None:
                if i < len(s.metrics):
                    s.metrics[i]["value"] = e.control.value or ""

            def on_label(e: Any, i: int = idx, s: Section = section) -> None:
                if i < len(s.metrics):
                    s.metrics[i]["label"] = e.control.value or ""

            rows.append(
                ft.Row(
                    [
                        self.text_field("Valor", metric.get("value", ""), on_value, width=140),
                        self.text_field("Etiqueta", metric.get("label", ""), on_label, expand=True),
                        self.icon_btn(
                            ft.Icons.DELETE_OUTLINE,
                            lambda e, i=idx, s=section: self.remove_metric(s, i),
                            "Quitar métrica",
                            color=U["danger"],
                        ),
                    ],
                    spacing=8,
                    vertical_alignment=ft.CrossAxisAlignment.CENTER,
                )
            )
        add_btn = self.btn(
            "Añadir métrica",
            ft.Icons.ADD,
            lambda e, s=section: self.add_metric(s),
            "outline",
            disabled=len(section.metrics) >= 4,
        )
        return ft.Column(
            [
                self.sub_label("Tarjetas de métricas (máx. 4 · valor corto + etiqueta)"),
                *rows,
                ft.Row([add_btn]),
            ],
            spacing=8,
        )

    def add_metric(self, section: Section) -> None:
        if len(section.metrics) < 4:
            section.metrics.append({"value": "", "label": ""})
        self.render()

    def remove_metric(self, section: Section, idx: int) -> None:
        if 0 <= idx < len(section.metrics):
            section.metrics.pop(idx)
        self.render()

    # -- tabla ------------------------------------------------------------------

    def _table_editor(self, section: Section) -> ft.Column:
        table = section.table
        assert table is not None
        grid_rows: list[Any] = []
        header_cells: list[Any] = []
        for c, header in enumerate(table.headers):
            width = 190 if c == 0 else 140
            header_cells.append(
                self.grid_field(
                    header,
                    lambda e, t=table, ci=c: t.headers.__setitem__(ci, e.control.value or ""),
                    width,
                    bold=True,
                    hint=f"Columna {c + 1}",
                )
            )
        grid_rows.append(ft.Row(header_cells, spacing=6))
        for r_idx, row in enumerate(table.rows):
            cells: list[Any] = []
            for c in range(len(table.headers)):
                value = row[c] if c < len(row) else ""
                width = 190 if c == 0 else 140
                cells.append(
                    self.grid_field(
                        value,
                        lambda e, t=table, ri=r_idx, ci=c: t.rows[ri].__setitem__(ci, e.control.value or ""),
                        width,
                        hint="",
                    )
                )
            grid_rows.append(ft.Row(cells, spacing=6))
        grid = ft.Row(scroll=ft.ScrollMode.AUTO, controls=[ft.Column(grid_rows, spacing=6)])
        buttons = ft.Row(
            [
                self.btn("Añadir fila", ft.Icons.ADD, lambda e, t=table: self.table_add_row(t), "outline"),
                self.btn("Añadir columna", ft.Icons.ADD, lambda e, t=table: self.table_add_column(t), "outline"),
                self.btn("Quitar última fila", ft.Icons.REMOVE, lambda e, t=table: self.table_remove_row(t), "outline", disabled=not table.rows),
                self.btn(
                    "Quitar última columna",
                    ft.Icons.REMOVE,
                    lambda e, t=table: self.table_remove_column(t),
                    "outline",
                    disabled=len(table.headers) <= 1,
                ),
            ],
            spacing=8,
            wrap=True,
        )
        return ft.Column(
            [
                self.sub_label("Tabla (edita las celdas como en una hoja de cálculo)"),
                grid,
                buttons,
                self.text_field(
                    "Pie o nota de la tabla (opcional)",
                    table.caption,
                    lambda e, t=table: setattr(t, "caption", e.control.value or ""),
                    hint="Ej.: Fuente: elaboración propia",
                ),
            ],
            spacing=8,
        )

    def grid_field(
        self,
        value: str,
        on_change: Any,
        width: float | None = None,
        bold: bool = False,
        hint: str | None = None,
        on_submit: Any = None,
        text_size: float = 12,
        expand: bool | int | None = None,
    ) -> ft.TextField:
        U = self.U
        return ft.TextField(
            value=value or "",
            on_change=on_change,
            on_submit=on_submit,
            width=width,
            expand=expand,
            dense=True,
            text_size=text_size,
            content_padding=ft.Padding.symmetric(horizontal=8, vertical=7),
            border=self.input_border(8),
            filled=True,
            bgcolor=U["input_bg"],
            color=U["text"],
            hint_text=hint or "",
            hint_style=ft.TextStyle(size=11, color=U["muted"]),
            text_style=ft.TextStyle(size=text_size, color=U["text"], weight=ft.FontWeight.BOLD if bold else ft.FontWeight.NORMAL),
        )

    def table_add_row(self, table: TableData) -> None:
        table.rows.append([""] * len(table.headers))
        self.render()

    def table_add_column(self, table: TableData) -> None:
        n = len(table.headers) + 1
        existing = {h.strip().lower() for h in table.headers}
        name = f"Columna {n}"
        while name.lower() in existing:
            n += 1
            name = f"Columna {n}"
        table.headers.append(name)
        for row in table.rows:
            row.append("")
        self.render()

    def table_remove_row(self, table: TableData) -> None:
        if table.rows:
            table.rows.pop()
        self.render()

    def table_remove_column(self, table: TableData) -> None:
        if len(table.headers) > 1:
            table.headers.pop()
            for row in table.rows:
                if row:
                    row.pop()
        self.render()

    # -- gráfico de sección ------------------------------------------------------

    @staticmethod
    def _fmt_number(value: Any) -> str:
        try:
            number = float(value)
        except (TypeError, ValueError):
            return str(value)
        if number.is_integer():
            return str(int(number))
        return f"{number:.4f}".rstrip("0").rstrip(".")

    def _set_chart_categories(self, chart: ChartSpec, text: str) -> None:
        chart.categories = parse_categories(text)

    def set_chart_type(self, chart: ChartSpec, value: str) -> None:
        chart.chart_type = value if value in CHART_TYPES else "bar"
        self.render()

    def _set_chart_stacked(self, chart: ChartSpec, value: Any) -> None:
        chart.stacked = bool(value)
        self.render()

    def add_chart_series(self, chart: ChartSpec) -> None:
        length = len(chart.categories) or 1
        chart.series.append({"name": f"Serie {len(chart.series) + 1}", "values": [0.0] * length})
        self.render()

    def remove_chart_series(self, chart: ChartSpec, idx: int) -> None:
        if 0 <= idx < len(chart.series):
            chart.series.pop(idx)
        self.render()

    def _chart_editor(self, section: Section) -> ft.Column:
        chart = section.chart
        assert chart is not None
        U = self.U
        type_dd = self.dropdown(
            "Tipo de gráfico",
            [(k, CHART_TYPE_LABELS[k]) for k in CHART_TYPES],
            chart.chart_type,
            lambda e, c=chart: self.set_chart_type(c, e.control.value),
            width=170,
        )
        title_field = self.text_field(
            "Título del gráfico",
            chart.title,
            lambda e, c=chart: setattr(c, "title", e.control.value or ""),
            on_submit=self._rerender_handler,
            expand=2,
        )
        stacked_cb = ft.Checkbox(
            label="Apilado (barras y líneas)",
            value=chart.stacked,
            on_change=lambda e, c=chart: self._set_chart_stacked(c, e.control.value),
            active_color=U["primary"],
            label_style=ft.TextStyle(size=12, color=U["text"]),
        )
        controls_row = ft.Row(
            [type_dd, title_field, ft.Container(content=stacked_cb, padding=ft.Padding.only(top=14))],
            spacing=10,
            wrap=True,
            vertical_alignment=ft.CrossAxisAlignment.CENTER,
        )
        cats_field = self.text_field(
            "Categorías del eje X (separadas por comas)",
            ", ".join(str(x) for x in chart.categories),
            lambda e, c=chart: self._set_chart_categories(c, e.control.value),
            on_submit=self._rerender_handler,
            hint="Ej.: T1, T2, T3, T4",
        )
        series_rows: list[Any] = []
        for i, serie in enumerate(chart.series):
            name = str(serie.get("name", ""))
            vals = ", ".join(self._fmt_number(v) for v in serie.get("values", []))
            series_rows.append(
                ft.Row(
                    [
                        self.text_field(
                            "Nombre de la serie",
                            name,
                            lambda e, c=chart, si=i: c.series[si].__setitem__("name", e.control.value or "") if si < len(c.series) else None,
                            width=190,
                            dense=True,
                        ),
                        self.text_field(
                            "Valores (separados por comas o espacios; decimales con punto)",
                            vals,
                            lambda e, c=chart, si=i: c.series[si].__setitem__("values", parse_numbers(e.control.value or "")) if si < len(c.series) else None,
                            on_submit=self._rerender_handler,
                            expand=True,
                            dense=True,
                        ),
                        self.icon_btn(
                            ft.Icons.DELETE_OUTLINE,
                            lambda e, c=chart, si=i: self.remove_chart_series(c, si),
                            "Quitar serie",
                            color=U["danger"],
                        ),
                    ],
                    spacing=8,
                    vertical_alignment=ft.CrossAxisAlignment.CENTER,
                )
            )
        add_series = ft.Row(
            [
                self.btn("Añadir serie", ft.Icons.ADD, lambda e, c=chart: self.add_chart_series(c), "outline"),
                self.btn("Actualizar vista previa", ft.Icons.REFRESH, self._rerender_handler, "text"),
            ],
            spacing=6,
            wrap=True,
        )
        preview = self.chart_preview_box(
            self.chart_preview_uri(chart),
            "Añade categorías y valores numéricos para ver la vista previa.",
        )
        return ft.Column(
            [
                self.sub_label("Gráfico de la sección"),
                controls_row,
                cats_field,
                self.sub_label("Series"),
                *series_rows,
                add_series,
                preview,
            ],
            spacing=10,
        )

    # -- vista previa de gráficos (secciones y hojas) -----------------------------

    def _palette_for_preview(self) -> Palette:
        derived, from_template = resolve_document_palette(self.doc)
        return derived if from_template else get_palette(self.doc.palette)

    def _chart_uri(self, spec: ChartSpec | None) -> str:
        if spec is None:
            return ""
        try:
            spec = spec.normalized()
            if not spec.series or not spec.categories:
                return ""
            if not any(serie.get("values") for serie in spec.series):
                return ""
        except Exception:
            return ""
        palette = self._palette_for_preview()
        payload = {
            "chart": spec.to_dict(),
            "palette": palette.key,
            "colors": list(palette.chart_colors),
            "bg": palette.bg,
        }
        key = hashlib.md5(json.dumps(payload, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()
        cached = self.chart_cache.get(key)
        if cached is not None:
            return cached
        out = self.session_dir / "ui_cache" / f"chart_{key}.png"
        from core.charts import render_chart_png

        rendered = render_chart_png(spec, palette, out, width=6.4, height=3.6, dpi=120)
        if not rendered:
            return ""
        uri = media_extractor.make_preview_data_uri(rendered, max_size=(1000, 600), quality=88)
        if uri:
            self.chart_cache[key] = uri
        return uri

    def chart_preview_uri(self, chart: ChartSpec | None) -> str:
        if chart is None:
            return ""
        return self._chart_uri(chart)

    def sheet_chart_preview_uri(self, sheet: SheetModel) -> str:
        try:
            from core.charts import resolve_sheet_chart

            spec = resolve_sheet_chart(sheet)
        except Exception:
            spec = None
        return self._chart_uri(spec)

    def chart_preview_box(self, uri: str, empty_text: str = "Completa los datos para ver la vista previa del gráfico.") -> ft.Container:
        U = self.U
        if uri:
            return ft.Container(
                bgcolor="#FFFFFF",
                border_radius=12,
                border=ft.Border.all(1, U["border"]),
                padding=8,
                height=330,
                alignment=ft.Alignment.CENTER,
                content=ft.Image(src=uri, height=310, fit=ft.BoxFit.CONTAIN),
            )
        return ft.Container(
            bgcolor=U["surface_alt"],
            border_radius=12,
            border=ft.Border.all(1, U["border"]),
            padding=16,
            height=120,
            alignment=ft.Alignment.CENTER,
            content=ft.Text(empty_text, size=12, color=U["muted"]),
        )

    # -- Multimedia -------------------------------------------------------------

    def set_media_tab(self, key: str) -> None:
        self.media_tab = key
        self.render()

    def set_photo_source(self, source: str) -> None:
        self.photo_source = source
        self.photo_results = []
        self.render()

    def on_media_target(self, e: Any) -> None:
        self.media_target = e.control.value or ""
        self.render()

    def _photo_query_change(self, e: Any) -> None:
        self.photo_query = e.control.value or ""

    def _mermaid_code_change(self, e: Any) -> None:
        self.mermaid_code = e.control.value or ""

    def on_mermaid_example(self, e: Any) -> None:
        key = e.control.value or ""
        self.mermaid_example_key = key
        if key in media_extractor.MERMAID_EXAMPLES:
            self.mermaid_code = media_extractor.MERMAID_EXAMPLES[key]
        self.mermaid_preview = None
        self.render()

    # -- Texto & Anti-IA (estudio de redacción) -------------------------------

    def set_texto_mode(self, mode: str) -> None:
        if self.texto_mode == mode:
            return
        self.texto_mode = mode
        if self.texto_raw.strip():
            self.run_texto_anti_ia(notify=False)
        self.render()

    def load_texto_example(self, e: Any = None) -> None:
        self.texto_raw = (
            "En el dinámico mundo actual, es crucial potenciar nuestras sinergias "
            "para llevar el negocio al siguiente nivel.\n\n"
            "Cabe destacar que implementar una plataforma robusta y de vanguardia "
            "juega un papel fundamental para reducir costes operativos un 25% y "
            "acelerar las entregas al cliente en menos de 48 horas.\n\n"
            "En conclusión, aprovechar al máximo estos datos nos permitirá tomar "
            "decisiones más rápidas de cara al futuro."
        )
        self.run_texto_anti_ia(notify=False)
        self.notify("Ejemplo cargado y procesado con el filtro Anti-IA.", "info", render=False)
        self.render()

    def analyze_texto_ai(self, e: Any = None) -> None:
        if not self.texto_raw.strip():
            self.notify("Pega o escribe un texto primero para analizarlo.", "info")
            return
        sig = anti_ia.analyze_ai_signals(self.texto_raw)
        self.texto_detected = list(sig["detected_cliches"])
        score = sig["score"]
        level = sig["level"]
        kind = "error" if score >= 55 else ("info" if score >= 25 else "ok")
        self.notify(f"Detector IA: {score}% ({level}) · {len(sig['reasons'])} señal(es) detectada(s).", kind)

    def clear_texto_input(self, e: Any = None) -> None:
        self.texto_raw = ""
        self.texto_detected = []
        self.render()

    def clear_texto_output(self, e: Any = None) -> None:
        self.texto_title = ""
        self.texto_output = ""
        self.texto_notes = ""
        self.texto_changes = []
        self.texto_bullets = []
        self.render()

    def clear_texto(self, e: Any = None) -> None:
        self.texto_raw = ""
        self.texto_title = ""
        self.texto_output = ""
        self.texto_notes = ""
        self.texto_changes = []
        self.texto_detected = []
        self.texto_bullets = []
        self.render()

    def run_texto_anti_ia(self, e: Any = None, notify: bool = True) -> None:
        res = anti_ia.process_free_text(self.texto_raw, mode=self.texto_mode, title_hint=self.texto_title)
        self.texto_title = res["title"]
        self.texto_output = res["cleaned_text"]
        self.texto_notes = res["notes"]
        self.texto_changes = res["changes"]
        self.texto_detected = res["detected_cliches"]
        self.texto_bullets = res["bullets"]
        if notify:
            if not self.texto_raw.strip():
                self.notify("Pega o escribe un texto primero para procesarlo.", "info", render=False)
            elif self.texto_changes:
                self.notify(f"Anti-IA aplicado: {anti_ia.summarize_changes(self.texto_changes)}.", "ok", render=False)
            else:
                self.notify("Texto verificado: no se detectaron clichés de IA.", "ok", render=False)
            self.render()

    async def copy_texto_output(self, e: Any = None) -> None:
        text = self.texto_output.strip()
        if not text:
            self.notify("No hay resultado para copiar todavía.", "info")
            return
        try:
            res = self.page.set_clipboard(text)
            if inspect.isawaitable(res):
                await res
            self.notify("Texto copiado al portapapeles.", "ok")
        except Exception as exc:
            self.notify(f"No se pudo copiar: {str(exc)[:100]}", "error")

    def send_texto_to_doc(self, e: Any = None) -> None:
        output = self.texto_output.strip()
        if not output and not self.texto_title.strip():
            self.notify("Procesa o escribe un texto en el resultado antes de añadirlo.", "info")
            return
        bullets: list[str] = []
        body = ""
        if self.texto_mode == "executive":
            for line in output.splitlines():
                clean_line = re.sub(r"^\s*[-•*]\s*", "", line).strip()
                if clean_line:
                    bullets.append(clean_line)
            bullets = bullets[: anti_ia.MAX_BULLETS]
        else:
            body = output
        sec = Section(
            id=new_id("sec"),
            kind="content",
            layout="bullets" if bullets else "auto",
            title=self.texto_title.strip() or "Nueva sección",
            body=body,
            bullets=bullets,
            notes=self.texto_notes.strip(),
        )
        insert_at = len(self.doc.sections)
        if insert_at > 0 and self.doc.sections[-1].kind == "closing":
            insert_at -= 1
        self.doc.sections.insert(insert_at, sec)
        self.expanded.add(sec.id)
        if not self.media_target:
            self.media_target = sec.id
        self.notify(f"Sección «{sec.title}» añadida al documento. Puedes verla en Editor.", "ok")

    def build_texto(self) -> list[Any]:
        U = self.U
        controls: list[Any] = [
            self.page_header(
                "Texto y Filtro Anti-IA",
                "Pega o escribe cualquier texto, elimina clichés y relleno de IA, edita el resultado e insértalo en tu documento.",
            )
        ]

        modes = [
            ("clean", "Limpieza directa", ft.Icons.CLEANING_SERVICES),
            ("executive", "Ejecutivo (3 viñetas)", ft.Icons.FORMAT_LIST_BULLETED),
            ("summary", "Título + Resumen", ft.Icons.SHORT_TEXT),
        ]
        mode_pills = [
            self.pill(label, self.texto_mode == key, lambda e, k=key: self.set_texto_mode(k), icon=icon)
            for key, label, icon in modes
        ]
        top_bar = self.card(
            ft.Row(
                [
                    ft.Row(mode_pills, wrap=True, spacing=8, run_spacing=8, expand=True),
                    self.btn("Borrar todo", ft.Icons.DELETE_SWEEP, self.clear_texto, "outline_danger"),
                ],
                spacing=10,
                vertical_alignment=ft.CrossAxisAlignment.CENTER,
            ),
            padding=14,
        )
        controls.append(top_bar)

        sig_in = anti_ia.analyze_ai_signals(self.texto_raw)
        detected = list(sig_in["detected_cliches"])
        in_score = sig_in["score"]
        in_level = sig_in["level"]
        in_reasons = list(sig_in["reasons"])

        raw_words = len([w for w in self.texto_raw.split() if w])
        out_words = len([w for w in self.texto_output.split() if w])
        sig_out = anti_ia.analyze_ai_signals(self.texto_output)
        out_banned = list(sig_out["detected_cliches"])
        out_score = sig_out["score"]

        if self.texto_raw.strip():
            if in_score >= 55:
                b_color, b_bg = U["danger"], U["danger_bg"]
            elif in_score >= 25:
                b_color, b_bg = U["warning"], U["warning_bg"]
            else:
                b_color, b_bg = U["success"], U["success_bg"]
            in_badge = ft.Container(
                bgcolor=b_bg,
                border_radius=12,
                padding=ft.Padding.symmetric(horizontal=10, vertical=4),
                border=ft.Border.all(1, b_color),
                content=ft.Text(
                    f"Señales IA: {in_score}% ({in_level})",
                    size=11,
                    weight=ft.FontWeight.W_600,
                    color=b_color,
                ),
            )
        else:
            in_badge = ft.Container(
                bgcolor=U["surface_alt"],
                border_radius=12,
                padding=ft.Padding.symmetric(horizontal=10, vertical=4),
                border=ft.Border.all(1, U["border"]),
                content=ft.Text(f"{raw_words} palabras", size=11, color=U["muted"]),
            )

        left_children: list[Any] = [
            ft.Row(
                [
                    ft.Text("1. Texto original", size=15.5, weight=ft.FontWeight.BOLD, color=U["text"], expand=True),
                    in_badge,
                ],
                vertical_alignment=ft.CrossAxisAlignment.CENTER,
            ),
            self.text_field(
                "Pega o escribe tu texto aquí",
                self.texto_raw,
                lambda e: setattr(self, "texto_raw", e.control.value or ""),
                hint="Pega o escribe un cuento, borrador, correo, texto generado por IA o notas…",
                multiline=True,
                min_lines=13,
                max_lines=22,
            ),
        ]
        if in_reasons:
            left_children.append(
                ft.Container(
                    bgcolor=U["surface_alt"],
                    border_radius=10,
                    padding=10,
                    border=ft.Border.all(1, U["border"]),
                    content=ft.Column(
                        [
                            ft.Text("Señales de IA detectadas:", size=11.5, weight=ft.FontWeight.W_600, color=U["text"]),
                            ft.Text("\n".join(f"• {r}" for r in in_reasons[:5]), size=11, color=U["muted"]),
                        ],
                        spacing=4,
                    ),
                )
            )
        if detected:
            chips = [
                ft.Container(
                    bgcolor=U["warning_bg"],
                    border_radius=8,
                    padding=ft.Padding.symmetric(horizontal=8, vertical=3),
                    border=ft.Border.all(1, U["warning"]),
                    content=ft.Text(term, size=11, color=U["warning"], weight=ft.FontWeight.W_600),
                )
                for term in detected[:8]
            ]
            left_children.append(ft.Row(chips, wrap=True, spacing=6, run_spacing=6))
        left_children.append(
            ft.Row(
                [
                    self.btn("Detectar IA", ft.Icons.RADAR, self.analyze_texto_ai, "tonal"),
                    self.btn("Aplicar filtro Anti-IA", ft.Icons.AUTO_FIX_HIGH, self.run_texto_anti_ia, "primary"),
                    self.btn("Borrar texto", ft.Icons.DELETE_OUTLINE, self.clear_texto_input, "outline_danger"),
                ],
                wrap=True,
                spacing=8,
            )
        )
        left_card = self.card(ft.Column(left_children, spacing=12), expand=1)

        orig_suffix = f" (antes {in_score}%)" if self.texto_raw.strip() else ""
        if self.texto_output.strip() and not out_banned and out_score <= 25:
            out_badge = ft.Container(
                bgcolor=U["success_bg"],
                border_radius=12,
                padding=ft.Padding.symmetric(horizontal=10, vertical=4),
                border=ft.Border.all(1, U["success"]),
                content=ft.Text(f"Limpio · IA {out_score}%{orig_suffix} · {out_words} pal.", size=11, weight=ft.FontWeight.W_600, color=U["success"]),
            )
        elif self.texto_output.strip() and (out_banned or out_score > 25):
            out_badge = ft.Container(
                bgcolor=U["warning_bg"],
                border_radius=12,
                padding=ft.Padding.symmetric(horizontal=10, vertical=4),
                border=ft.Border.all(1, U["warning"]),
                content=ft.Text(f"IA {out_score}%{orig_suffix} · {out_words} pal.", size=11, weight=ft.FontWeight.W_600, color=U["warning"]),
            )
        else:
            out_badge = ft.Container(
                bgcolor=U["surface_alt"],
                border_radius=12,
                padding=ft.Padding.symmetric(horizontal=10, vertical=4),
                border=ft.Border.all(1, U["border"]),
                content=ft.Text("Esperando texto", size=11, color=U["muted"]),
            )

        right_children: list[Any] = [
            ft.Row(
                [
                    ft.Text("2. Resultado editable", size=15.5, weight=ft.FontWeight.BOLD, color=U["text"], expand=True),
                    out_badge,
                ],
                vertical_alignment=ft.CrossAxisAlignment.CENTER,
            ),
            self.text_field(
                "Título sugerido (editable)",
                self.texto_title,
                lambda e: setattr(self, "texto_title", e.control.value or ""),
                hint="Título orientado a resultados…",
            ),
            self.text_field(
                "Texto editado (puedes modificarlo libremente)",
                self.texto_output,
                lambda e: setattr(self, "texto_output", e.control.value or ""),
                hint="Aquí aparecerá el texto limpio y listo para escribir, editar o copiar…",
                multiline=True,
                min_lines=11,
                max_lines=18,
            ),
        ]
        if self.texto_notes or self.texto_mode in ("executive", "summary"):
            right_children.append(
                self.text_field(
                    "Notas del orador / detalle adicional",
                    self.texto_notes,
                    lambda e: setattr(self, "texto_notes", e.control.value or ""),
                    hint="Contenido extendido que se guarda en Notas…",
                    multiline=True,
                    min_lines=2,
                    max_lines=5,
                )
            )
        if self.texto_changes:
            shown_changes = "\n".join(f"• {c}" for c in self.texto_changes[:5])
            if len(self.texto_changes) > 5:
                shown_changes += f"\n… y {len(self.texto_changes) - 5} más"
            right_children.append(
                ft.Container(
                    bgcolor=U["surface_alt"],
                    border_radius=10,
                    padding=10,
                    border=ft.Border.all(1, U["border"]),
                    content=ft.Column(
                        [
                            ft.Text(
                                f"Ajustes aplicados ({len(self.texto_changes)}):",
                                size=11.5,
                                weight=ft.FontWeight.W_600,
                                color=U["text"],
                            ),
                            ft.Text(shown_changes, size=11, color=U["muted"]),
                        ],
                        spacing=4,
                    ),
                )
            )
        right_children.append(
            ft.Row(
                [
                    self.btn("Copiar resultado", ft.Icons.CONTENT_COPY, self.copy_texto_output, "outline"),
                    self.btn("Añadir al documento", ft.Icons.ADD_TO_QUEUE, self.send_texto_to_doc, "tonal"),
                    self.btn("Borrar resultado", ft.Icons.DELETE_OUTLINE, self.clear_texto_output, "outline_danger"),
                    self.btn("Ir al Editor", ft.Icons.EDIT_NOTE, lambda e: self.go("editor"), "text"),
                ],
                wrap=True,
                spacing=8,
                run_spacing=8,
            )
        )
        right_card = self.card(ft.Column(right_children, spacing=12), expand=1)

        controls.append(
            ft.Row(
                [left_card, right_card],
                spacing=16,
                vertical_alignment=ft.CrossAxisAlignment.START,
            )
        )
        return controls

    def build_multimedia(self) -> list[Any]:
        U = self.U
        controls: list[Any] = [
            self.page_header(
                "Multimedia",
                "Añade imágenes a las secciones desde tus archivos, fotos web sin marca de agua o diagramas Mermaid.",
            )
        ]
        targets = self.target_sections()
        target_ids = {s.id for s in targets}
        if self.media_target not in target_ids:
            self.media_target = targets[0].id if targets else ""

        target = self.target_section()
        target_cols: list[Any] = [
            ft.Icon(ft.Icons.PHOTO_LIBRARY, size=20, color=U["primary"]),
            ft.Text("Sección destino", size=12.5, weight=ft.FontWeight.W_600, color=U["text"]),
        ]
        if target is not None:
            options = [
                (s.id, f"{i:02d} · {s.title or '(Sin título)'}")
                for i, s in enumerate(self.doc.sections, start=1)
                if s.id in target_ids
            ]
            target_cols.append(
                self.dropdown(
                    "Todo lo que insertes se aplicará aquí",
                    options,
                    self.media_target,
                    self.on_media_target,
                    width=420,
                )
            )
            if target.image and os.path.exists(target.image):
                uri = self.preview_uri(target.image)
                if uri:
                    target_cols.append(
                        ft.Row(
                            [
                                ft.Image(src=uri, width=74, height=50, fit=ft.BoxFit.COVER, border_radius=7),
                                ft.Text("Ya tiene imagen: al insertar otra se sustituye.", size=11, color=U["muted"]),
                            ],
                            spacing=8,
                            vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        )
                    )
        else:
            target_cols.append(
                ft.Text(
                    "No hay secciones de contenido donde insertar. Añade una en el Editor o genera un documento nuevo.",
                    size=12,
                    color=U["warning"],
                )
            )
        controls.append(
            self.card(
                ft.Row(target_cols, spacing=12, wrap=True, vertical_alignment=ft.CrossAxisAlignment.CENTER),
                padding=14,
                bg=U["surface_alt"],
            )
        )

        tabs = ft.Row(
            [
                self.pill("Extraer de archivos", self.media_tab == "extraer", lambda e: self.set_media_tab("extraer"), ft.Icons.INSERT_DRIVE_FILE),
                self.pill("Fotos web", self.media_tab == "fotos", lambda e: self.set_media_tab("fotos"), ft.Icons.PHOTO_LIBRARY),
                self.pill("Diagramas Mermaid", self.media_tab == "mermaid", lambda e: self.set_media_tab("mermaid"), ft.Icons.ACCOUNT_TREE),
            ],
            spacing=8,
            wrap=True,
        )
        controls.append(tabs)

        if self.media_tab == "extraer":
            controls.extend(self._media_extract_tab())
        elif self.media_tab == "fotos":
            controls.extend(self._media_photos_tab())
        else:
            controls.extend(self._media_mermaid_tab())
        return controls

    # -- pestaña Extraer --------------------------------------------------------

    def _media_extract_tab(self) -> list[Any]:
        U = self.U
        disabled = bool(self.busy)
        head = self.card(
            ft.Column(
                [
                    ft.Text(
                        "Saca imágenes y tablas de tus propios archivos (PDF, PowerPoint, Word, Excel).",
                        size=14,
                        weight=ft.FontWeight.BOLD,
                        color=U["text"],
                    ),
                    ft.Text(
                        "Los archivos no salen del equipo: se leen en local y las imágenes se guardan en la carpeta temporal de la sesión.",
                        size=12,
                        color=U["muted"],
                    ),
                    ft.Row(
                        [
                            self.btn("Elegir archivos", ft.Icons.UPLOAD_FILE, lambda e: self.page.run_task(self.run_extract), "primary", disabled=disabled),
                            self.btn(
                                "Limpiar resultados",
                                ft.Icons.CLEANING_SERVICES,
                                self.clear_extract_results,
                                "text",
                                disabled=disabled or not self.extract_results,
                            ),
                        ],
                        spacing=8,
                        wrap=True,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                ],
                spacing=6,
            )
        )
        controls: list[Any] = [head]
        if not self.extract_results:
            controls.append(
                self.card(
                    ft.Column(
                        [
                            ft.Icon(ft.Icons.INSERT_DRIVE_FILE, size=34, color=U["muted"]),
                            ft.Text(
                                "Todavía no has extraído nada. Pulsa «Elegir archivos» y selecciona uno o varios PDF, PPTX, DOCX o XLSX.",
                                size=12.5,
                                color=U["muted"],
                                text_align=ft.TextAlign.CENTER,
                            ),
                        ],
                        horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                        spacing=8,
                    ),
                    padding=26,
                )
            )
            return controls

        for res in self.extract_results:
            children: list[Any] = [
                ft.Row(
                    [
                        ft.Icon(ft.Icons.DESCRIPTION, size=18, color=U["primary"]),
                        ft.Text(res.source_name, size=14, weight=ft.FontWeight.BOLD, color=U["text"], expand=True),
                    ],
                    spacing=8,
                ),
                ft.Text(res.summary(), size=12, color=U["muted"]),
            ]
            for warning in res.warnings[:3]:
                children.append(
                    ft.Row(
                        [
                            ft.Icon(ft.Icons.WARNING_AMBER, size=15, color=U["warning"]),
                            ft.Text(warning, size=11.5, color=U["warning"], expand=True),
                        ],
                        spacing=6,
                    )
                )

            if res.images:
                children.append(self.sub_label(f"Imágenes ({len(res.images)})"))
                img_cards: list[Any] = []
                for img in res.images:
                    uri = self.preview_uri(img.path)
                    if uri:
                        thumb: Any = ft.Image(src=uri, height=118, fit=ft.BoxFit.COVER, border_radius=8)
                    else:
                        thumb = ft.Container(
                            height=118,
                            bgcolor=U["surface_alt"],
                            border_radius=8,
                            alignment=ft.Alignment.CENTER,
                            content=ft.Icon(ft.Icons.BROKEN_IMAGE, color=U["muted"]),
                        )
                    dims = f"{img.width} × {img.height}" if img.width and img.height else "Imagen"
                    img_cards.append(
                        ft.Container(
                            width=212,
                            bgcolor=U["surface_alt"],
                            border_radius=12,
                            padding=8,
                            border=ft.Border.all(1, U["border"]),
                            content=ft.Column(
                                [
                                    thumb,
                                    ft.Text(
                                        img.label or "Imagen extraída",
                                        size=11.5,
                                        weight=ft.FontWeight.W_600,
                                        color=U["text"],
                                        max_lines=1,
                                        overflow=ft.TextOverflow.ELLIPSIS,
                                    ),
                                    ft.Text(dims, size=10.5, color=U["muted"]),
                                    self.btn(
                                        "Insertar en la sección",
                                        ft.Icons.ADD_PHOTO_ALTERNATE,
                                        lambda e, im=img: self.insert_extracted_image(im),
                                        "tonal",
                                        disabled=disabled or self.target_section() is None,
                                    ),
                                ],
                                spacing=5,
                            ),
                        )
                    )
                children.append(ft.Row(img_cards, wrap=True, spacing=10, run_spacing=10))

            if res.tables:
                children.append(self.sub_label(f"Tablas ({len(res.tables)})"))
                for tbl in res.tables:
                    children.append(
                        ft.Container(
                            bgcolor=U["surface_alt"],
                            border_radius=12,
                            padding=12,
                            border=ft.Border.all(1, U["border"]),
                            content=ft.Column(
                                [
                                    ft.Text(tbl.label or "Tabla extraída", size=12.5, weight=ft.FontWeight.W_600, color=U["text"]),
                                    ft.Container(
                                        bgcolor=U["input_bg"],
                                        border_radius=8,
                                        padding=10,
                                        border=ft.Border.all(1, U["border"]),
                                        content=ft.Text(
                                            tbl.preview_text(),
                                            size=11.5,
                                            color=U["text"],
                                            font_family="Consolas",
                                        ),
                                    ),
                                    ft.Row(
                                        [
                                            self.btn(
                                                "Insertar como nueva diapositiva",
                                                ft.Icons.NOTE_ADD,
                                                lambda e, t=tbl: self.insert_table_as_section(t),
                                                "tonal",
                                                disabled=disabled,
                                            ),
                                            self.btn(
                                                "Usar en la sección destino",
                                                ft.Icons.CONTENT_PASTE,
                                                lambda e, t=tbl: self.use_table_in_target(t),
                                                "outline",
                                                disabled=disabled or self.target_section() is None,
                                            ),
                                        ],
                                        spacing=8,
                                        wrap=True,
                                    ),
                                ],
                                spacing=8,
                            ),
                        )
                    )
            if not res.images and not res.tables:
                children.append(
                    ft.Text("Este archivo no contiene imágenes ni tablas que se puedan extraer.", size=12, color=U["muted"])
                )
            controls.append(self.card(ft.Column(children, spacing=10)))
        return controls

    def clear_extract_results(self, e: Any = None) -> None:
        self.extract_results = []
        self.notify("Resultados de extracción vaciados.", "info")

    async def run_extract(self) -> None:
        if self.busy:
            return
        try:
            files = await self.file_picker.pick_files(
                dialog_title="Elige archivos para extraer imágenes y tablas",
                file_type=ft.FilePickerFileType.CUSTOM,
                allowed_extensions=["pdf", "pptx", "docx", "xlsx"],
                allow_multiple=True,
            )
        except Exception as exc:
            self.notify(f"No se pudo abrir el selector de archivos: {str(exc)[:140]}", "error")
            return
        if not files:
            return
        paths = [getattr(f, "path", None) for f in files]
        paths = [p for p in paths if p]
        if not paths:
            self.notify("No se recibieron rutas de archivo.", "error")
            return
        self.busy = f"Extrayendo contenido de {len(paths)} archivo(s)..."
        self.toast = None
        self.render()
        await asyncio.sleep(0.05)
        results: list[Any] = []
        errors: list[str] = []
        for path in paths:
            try:
                res = await asyncio.to_thread(media_extractor.extract_from_file, path, self.session_dir)
                results.append(res)
            except MediaError as exc:
                errors.append(f"{os.path.basename(path)}: {exc}")
            except Exception as exc:
                errors.append(f"{os.path.basename(path)}: {str(exc)[:120]}")
        self.busy = None
        self.extract_results = results
        if errors:
            self.notify("Algunos archivos fallaron → " + " · ".join(errors[:2]), "error")
        elif results:
            total_img = sum(len(r.images) for r in results)
            total_tbl = sum(len(r.tables) for r in results)
            self.notify(f"Extracción lista: {total_img} imagen(es) y {total_tbl} tabla(s).", "ok")
        else:
            self.render()

    def _copy_table(self, table: TableData) -> TableData:
        return TableData.from_dict(table.to_dict()) or default_table()

    def insert_extracted_image(self, image: Any) -> None:
        target = self.target_section()
        if target is None:
            self.notify("No hay sección destino. Añade una sección en el Editor.", "error")
            return
        target.image = image.path
        if not target.image_caption:
            target.image_caption = ""
        self.notify(f"Imagen insertada en «{target.title or 'Sin título'}».", "ok")

    def use_table_in_target(self, table: Any) -> None:
        target = self.target_section()
        if target is None:
            self.notify("No hay sección destino. Añade una sección en el Editor.", "error")
            return
        target.table = self._copy_table(table.table)
        target.kind = "table"
        target.layout = "table"
        if not target.title:
            target.title = table.label or "Tabla"
        self.notify(f"Tabla aplicada a «{target.title or 'Sin título'}».", "ok")

    def insert_table_as_section(self, table: Any) -> None:
        section = Section(
            kind="table",
            layout="table",
            title=table.label or "Tabla extraída",
            subtitle=f"Fuente: {table.source_name}",
            table=self._copy_table(table.table),
        ).normalized()
        self._insert_section(section)
        self.notify("Tabla insertada como nueva sección antes del cierre.", "ok")

    def _insert_section(self, section: Section) -> None:
        insert_at = len(self.doc.sections)
        for i, current in enumerate(self.doc.sections):
            if current.kind == "closing":
                insert_at = i
                break
        self.doc.sections.insert(insert_at, section)
        self.expanded.add(section.id)

    # -- pestaña Fotos web ------------------------------------------------------

    def _media_photos_tab(self) -> list[Any]:
        U = self.U
        disabled = bool(self.busy)
        source = self.photo_source
        source_name = "Unsplash" if source == "unsplash" else "Pexels"
        key_value = self.keys.get(source, "")
        head = self.card(
            ft.Column(
                [
                    ft.Row(
                        [
                            self.pill("Unsplash", source == "unsplash", lambda e: self.set_photo_source("unsplash"), ft.Icons.PHOTO_LIBRARY),
                            self.pill("Pexels", source == "pexels", lambda e: self.set_photo_source("pexels"), ft.Icons.PHOTO_LIBRARY),
                            ft.Text("Fotos gratuitas y sin marca de agua.", size=11.5, color=U["muted"]),
                        ],
                        spacing=8,
                        wrap=True,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                    ft.Row(
                        [
                            self.text_field(
                                f"API Key de {source_name}",
                                key_value,
                                self._key_change(source),
                                hint="Se guarda en RAM salvo que marques «Recordar en este PC»",
                                password=True,
                                on_blur=self._key_blur(source),
                                expand=2,
                            ),
                            self.btn(
                                f"Conseguir clave de {source_name}",
                                ft.Icons.OPEN_IN_NEW,
                                lambda e, src=source: self.open_url(media_extractor.source_label_url(src)),
                                "text",
                            ),
                        ],
                        spacing=8,
                        wrap=True,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                    ft.Row(
                        [
                            ft.Checkbox(
                                label="Recordar en este PC",
                                value=self.remember_keys,
                                on_change=self.on_toggle_remember,
                                active_color=U["primary"],
                                label_style=ft.TextStyle(size=12, color=U["text"]),
                            ),
                            ft.Text("Las claves de IA y fotos comparten esta casilla.", size=11, color=U["muted"]),
                        ],
                        spacing=8,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                    ft.Row(
                        [
                            self.text_field(
                                "¿Qué buscas?",
                                self.photo_query,
                                self._photo_query_change,
                                hint="Ej.: equipo de trabajo, oficina luminosa, logística",
                                on_submit=lambda e: self.page.run_task(self.run_photo_search),
                                expand=True,
                            ),
                            self.btn("Buscar fotos", ft.Icons.SEARCH, lambda e: self.page.run_task(self.run_photo_search), "primary", disabled=disabled),
                        ],
                        spacing=10,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                ],
                spacing=8,
            )
        )
        controls: list[Any] = [head]
        if not self.photo_results:
            controls.append(
                self.card(
                    ft.Column(
                        [
                            ft.Icon(ft.Icons.SEARCH, size=34, color=U["muted"]),
                            ft.Text(
                                "Escribe una búsqueda y pulsa «Buscar fotos». Las miniaturas se descargan en la sesión temporal; "
                                "la foto grande solo se descarga cuando la insertas.",
                                size=12.5,
                                color=U["muted"],
                                text_align=ft.TextAlign.CENTER,
                            ),
                        ],
                        horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                        spacing=8,
                    ),
                    padding=26,
                )
            )
            return controls

        cards: list[Any] = []
        for photo in self.photo_results:
            uri = self.preview_uri(photo.thumb_path)
            if uri:
                thumb: Any = ft.Image(src=uri, height=130, fit=ft.BoxFit.COVER, border_radius=8)
            else:
                thumb = ft.Container(
                    height=130,
                    bgcolor=U["surface_alt"],
                    border_radius=8,
                    alignment=ft.Alignment.CENTER,
                    content=ft.Icon(ft.Icons.BROKEN_IMAGE, color=U["muted"]),
                )
            desc = (photo.description or "Foto sin descripción").strip()
            cards.append(
                ft.Container(
                    width=228,
                    bgcolor=U["surface_alt"],
                    border_radius=12,
                    padding=8,
                    border=ft.Border.all(1, U["border"]),
                    content=ft.Column(
                        [
                            thumb,
                            ft.Text(desc[:70], size=11.5, weight=ft.FontWeight.W_600, color=U["text"], max_lines=2, overflow=ft.TextOverflow.ELLIPSIS),
                            ft.Text(
                                f"{photo.author or 'Autor desconocido'} · {photo.source.title()}",
                                size=10.5,
                                color=U["muted"],
                                max_lines=1,
                                overflow=ft.TextOverflow.ELLIPSIS,
                            ),
                            self.btn(
                                "Insertar en la sección",
                                ft.Icons.ADD_PHOTO_ALTERNATE,
                                lambda e, ph=photo: self.page.run_task(self.insert_photo, ph),
                                "tonal",
                                disabled=disabled or self.target_section() is None,
                            ),
                        ],
                        spacing=5,
                    ),
                )
            )
        controls.append(ft.Row(cards, wrap=True, spacing=10, run_spacing=10))
        return controls

    async def run_photo_search(self) -> None:
        if self.busy:
            return
        query = self.photo_query.strip()
        if not query:
            self.notify("Escribe qué quieres buscar en fotos.", "error")
            return
        source = self.photo_source
        key = self.keys.get(source, "").strip()
        source_name = "Unsplash" if source == "unsplash" else "Pexels"
        if not key:
            self.notify(f"Falta la API Key de {source_name}. Consíguela gratis con el botón de arriba.", "error")
            return
        self.busy = f"Buscando fotos en {source_name}..."
        self.toast = None
        self.render()
        await asyncio.sleep(0.05)
        try:
            results = await asyncio.to_thread(media_extractor.search_photos, source, query, key, self.session_dir, 12)
        except MediaError as exc:
            self.busy = None
            self.notify(str(exc), "error")
            return
        except Exception as exc:
            self.busy = None
            self.notify(f"No se pudo buscar en {source_name}: {str(exc)[:180]}", "error")
            return
        self.busy = None
        self.photo_results = list(results)
        self.preview_cache = {k: v for k, v in self.preview_cache.items() if not k.startswith(str(self.session_dir / "web"))}
        self.notify(f"{len(self.photo_results)} foto(s) encontradas en {source_name}.", "ok")

    async def insert_photo(self, photo: Any) -> None:
        if self.busy:
            return
        target = self.target_section()
        if target is None:
            self.notify("No hay sección destino. Añade una sección en el Editor.", "error")
            return
        self.busy = "Descargando la foto e insertándola..."
        self.render()
        await asyncio.sleep(0.05)
        try:
            path = await asyncio.to_thread(media_extractor.download_photo, photo, self.session_dir)
        except MediaError as exc:
            self.busy = None
            self.notify(str(exc), "error")
            return
        except Exception as exc:
            self.busy = None
            self.notify(f"No se pudo descargar la foto: {str(exc)[:160]}", "error")
            return
        self.busy = None
        target.image = path
        if not target.image_caption and photo.description:
            target.image_caption = photo.description.strip()[:110]
        self.notify(f"Foto insertada en «{target.title or 'Sin título'}».", "ok")

    # -- pestaña Mermaid --------------------------------------------------------

    def _media_mermaid_tab(self) -> list[Any]:
        U = self.U
        disabled = bool(self.busy)
        examples = [(key, key) for key in media_extractor.MERMAID_EXAMPLES]
        palette = self.palette
        bg = normalize_hex(palette.bg).lstrip("#") if palette.is_dark else "FFFFFF"
        head = self.card(
            ft.Column(
                [
                    ft.Text(
                        "Diagramas de flujo y esquemas con sintaxis Mermaid, renderizados a PNG con mermaid.ink.",
                        size=12.5,
                        color=U["muted"],
                    ),
                    ft.Row(
                        [
                            self.dropdown(
                                "Ejemplo",
                                examples,
                                self.mermaid_example_key,
                                self.on_mermaid_example,
                                width=220,
                            ),
                            self.text_field(
                                "Código Mermaid",
                                self.mermaid_code,
                                self._mermaid_code_change,
                                multiline=True,
                                min_lines=4,
                                max_lines=9,
                                expand=True,
                                hint="flowchart LR; A[Idea] --> B[Resultado]",
                            ),
                        ],
                        spacing=10,
                        vertical_alignment=ft.CrossAxisAlignment.START,
                    ),
                    ft.Row(
                        [
                            self.btn("Generar diagrama", ft.Icons.DRAW, lambda e: self.page.run_task(self.run_mermaid), "primary", disabled=disabled),
                            ft.Text(
                                f"Fondo del diagrama: {'oscuro (paleta del documento)' if palette.is_dark else 'claro'}.",
                                size=11,
                                color=U["muted"],
                            ),
                        ],
                        spacing=8,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                ],
                spacing=8,
            )
        )
        controls: list[Any] = [head]
        if self.mermaid_preview and os.path.exists(self.mermaid_preview):
            uri = self.preview_uri(self.mermaid_preview)
            controls.append(
                self.card(
                    ft.Column(
                        [
                            ft.Container(
                                bgcolor=normalize_hex(palette.bg) if palette.is_dark else "#FFFFFF",
                                border_radius=12,
                                padding=10,
                                alignment=ft.Alignment.CENTER,
                                content=ft.Image(src=uri, height=300, fit=ft.BoxFit.CONTAIN)
                                if uri
                                else ft.Text("No se pudo cargar la vista previa.", size=12, color=U["muted"]),
                            ),
                            ft.Row(
                                [
                                    self.btn(
                                        "Insertar en la sección destino",
                                        ft.Icons.ADD_PHOTO_ALTERNATE,
                                        self.insert_mermaid_in_target,
                                        "tonal",
                                        disabled=disabled or self.target_section() is None,
                                    ),
                                    self.btn(
                                        "Insertar como sección nueva",
                                        ft.Icons.NOTE_ADD,
                                        self.insert_mermaid_as_section,
                                        "outline",
                                        disabled=disabled,
                                    ),
                                ],
                                spacing=8,
                                wrap=True,
                            ),
                        ],
                        spacing=10,
                    )
                )
            )
        else:
            controls.append(
                self.card(
                    ft.Column(
                        [
                            ft.Icon(ft.Icons.ACCOUNT_TREE, size=34, color=U["muted"]),
                            ft.Text(
                                "Elige un ejemplo o escribe tu código y pulsa «Generar diagrama» para ver la vista previa. "
                                "Necesita conexión a internet para llamar a mermaid.ink.",
                                size=12.5,
                                color=U["muted"],
                                text_align=ft.TextAlign.CENTER,
                            ),
                        ],
                        horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                        spacing=8,
                    ),
                    padding=26,
                )
            )
        return controls

    async def run_mermaid(self) -> None:
        if self.busy:
            return
        code = self.mermaid_code.strip()
        if not code:
            self.notify("Escribe el código del diagrama Mermaid.", "error")
            return
        palette = self.palette
        bg = normalize_hex(palette.bg).lstrip("#") if palette.is_dark else "FFFFFF"
        out = self.session_dir / f"mermaid_{new_id('m')}.png"
        self.busy = "Renderizando el diagrama con mermaid.ink..."
        self.toast = None
        self.render()
        await asyncio.sleep(0.05)
        try:
            path = await asyncio.to_thread(media_extractor.render_mermaid, code, out, bg)
        except MediaError as exc:
            self.busy = None
            self.notify(str(exc), "error")
            return
        except Exception as exc:
            self.busy = None
            self.notify(f"No se pudo generar el diagrama: {str(exc)[:180]}", "error")
            return
        self.busy = None
        self.mermaid_preview = path
        self.notify("Diagrama generado. Revísalo y elige dónde insertarlo.", "ok")

    def insert_mermaid_in_target(self, e: Any = None) -> None:
        target = self.target_section()
        if target is None:
            self.notify("No hay sección destino. Añade una sección en el Editor.", "error")
            return
        if not self.mermaid_preview or not os.path.exists(self.mermaid_preview):
            self.notify("Genera primero el diagrama.", "error")
            return
        target.image = self.mermaid_preview
        if not target.image_caption:
            target.image_caption = f"Diagrama: {self.mermaid_example_key}"
        self.notify(f"Diagrama insertado en «{target.title or 'Sin título'}».", "ok")

    def insert_mermaid_as_section(self, e: Any = None) -> None:
        if not self.mermaid_preview or not os.path.exists(self.mermaid_preview):
            self.notify("Genera primero el diagrama.", "error")
            return
        title = self.mermaid_example_key if self.mermaid_example_key and self.mermaid_example_key != "Flujo" else "Diagrama de flujo"
        section = Section(
            kind="content",
            layout="image_full",
            title=f"Diagrama: {title}",
            subtitle="Esquema del proceso",
            image=self.mermaid_preview,
            image_caption=f"Diagrama: {title}",
            notes="Explica el diagrama paso a paso antes de pasar a la siguiente sección.",
        ).normalized()
        self._insert_section(section)
        self.notify("Diagrama insertado como sección nueva antes del cierre.", "ok")

    # -- Excel ------------------------------------------------------------------

    def active_sheet_model(self) -> SheetModel | None:
        sheets = self.doc.sheets
        if not sheets:
            return None
        if not (0 <= self.active_sheet < len(sheets)):
            self.active_sheet = 0
        return sheets[self.active_sheet]

    def confirm_action(self, title: str, detail: str, confirm_label: str, on_confirm: Any) -> None:
        U = self.U
        dialog = ft.AlertDialog(
            modal=True,
            bgcolor=U["surface"],
            title=ft.Text(title, size=17, weight=ft.FontWeight.BOLD, color=U["text"]),
            content=ft.Text(detail, size=13, color=U["text"]),
            actions=[
                ft.TextButton(
                    content="Cancelar",
                    on_click=lambda ev: self.page.pop_dialog(),
                    style=ft.ButtonStyle(color=U["muted"]),
                ),
                ft.FilledButton(
                    content=confirm_label,
                    icon=ft.Icons.DELETE_OUTLINE,
                    on_click=on_confirm,
                    style=ft.ButtonStyle(bgcolor=U["danger"], color="#FFFFFF", shape=ft.RoundedRectangleBorder(radius=10)),
                ),
            ],
        )
        self.page.show_dialog(dialog)

    def select_sheet(self, idx: int) -> None:
        self.active_sheet = idx
        self.render()

    def add_sheet(self, e: Any = None) -> None:
        names = [s.name for s in self.doc.sheets]
        n = len(self.doc.sheets) + 1
        while f"Hoja {n}" in names:
            n += 1
        sheet = ai_engine.blank_sheet(f"Hoja {n}", names)
        if not sheet.title:
            sheet.title = f"Hoja {n}"
        self.doc.sheets.append(sheet)
        self.active_sheet = len(self.doc.sheets) - 1
        self.chart_cache.clear()
        self.notify(f"Hoja «{sheet.name}» añadida.", "ok")

    def ask_delete_sheet(self, idx: int) -> None:
        sheet = self.doc.sheets[idx]
        self.confirm_action(
            "¿Eliminar la hoja?",
            f"Se eliminará «{sheet.name}» con sus datos y su gráfico de este documento. No se puede deshacer.",
            "Eliminar hoja",
            lambda ev, i=idx: self.delete_sheet(i),
        )

    def delete_sheet(self, idx: int) -> None:
        try:
            self.page.pop_dialog()
        except Exception:
            pass
        if 0 <= idx < len(self.doc.sheets):
            name = self.doc.sheets[idx].name
            self.doc.sheets.pop(idx)
            self.active_sheet = max(0, min(self.active_sheet, len(self.doc.sheets) - 1))
            self.chart_cache.clear()
            self.notify(f"Hoja «{name}» eliminada.", "info")

    def _sheet_name_change(self, sheet: SheetModel) -> tuple[Any, Any]:
        def sanitize(raw: str) -> str:
            others = [s.name for s in self.doc.sheets if s is not sheet]
            base = re.sub(r"[\[\]:*?/\\]", " ", raw or "").strip()[:31].strip() or "Hoja"
            candidate = base
            n = 2
            while candidate.strip().lower() in {o.strip().lower() for o in others}:
                tail = f" {n}"
                candidate = base[: 31 - len(tail)] + tail
                n += 1
            return candidate

        def on_change(e: Any) -> None:
            sheet.name = e.control.value or ""

        def on_blur_or_submit(e: Any) -> None:
            sheet.name = sanitize(e.control.value or "")

        def on_submit(e: Any) -> None:
            sheet.name = sanitize(e.control.value or "")
            self.render()

        return on_change, on_blur_or_submit, on_submit

    def _sheet_header_handlers(self, sheet: SheetModel, col_idx: int, initial: str) -> tuple[Any, Any]:
        def on_change(e: Any) -> None:
            sheet.headers[col_idx] = e.control.value or ""

        def on_blur(e: Any) -> None:
            new = (sheet.headers[col_idx] or "").strip() or f"Columna {col_idx + 1}"
            sheet.headers[col_idx] = new
            if initial != new:
                if initial in sheet.column_formats:
                    fmt = sheet.column_formats.pop(initial)
                    sheet.column_formats[new] = fmt
                else:
                    sheet.column_formats.setdefault(new, "text")

        return on_change, on_blur

    def _sheet_cell_change(self, sheet: SheetModel, r: int, c: int) -> Any:
        def handler(e: Any) -> None:
            if 0 <= r < len(sheet.rows) and 0 <= c < len(sheet.rows[r]):
                sheet.rows[r][c] = e.control.value or ""

        return handler

    def toggle_total_row(self, sheet: SheetModel, r: int, checked: bool) -> None:
        totals = set(sheet.total_rows)
        if checked:
            totals.add(r)
        else:
            totals.discard(r)
        sheet.total_rows = sorted(i for i in totals if 0 <= i < len(sheet.rows))
        self.chart_cache.clear()
        self.render()

    def set_column_format(self, sheet: SheetModel, col_idx: int, fmt: str) -> None:
        if col_idx >= len(sheet.headers):
            return
        header = sheet.headers[col_idx]
        sheet.column_formats[header] = fmt if fmt in SHEET_FORMATS else "text"
        self.chart_cache.clear()
        self.render()

    def recalc_sheet(self, e: Any = None) -> None:
        sheet = self.active_sheet_model()
        if sheet is None:
            return
        self.chart_cache.clear()
        self.notify("Cálculos y formatos actualizados.", "ok", render=False)
        self.render()

    def sheet_add_row(self, sheet: SheetModel) -> None:
        sheet.rows.append([""] * len(sheet.headers))
        self.render()

    def sheet_remove_row(self, sheet: SheetModel) -> None:
        if sheet.rows:
            last = len(sheet.rows) - 1
            sheet.rows.pop()
            sheet.total_rows = [r for r in sheet.total_rows if r < last]
        self.render()

    def sheet_add_column(self, sheet: SheetModel) -> None:
        n = len(sheet.headers) + 1
        existing = {h.strip().lower() for h in sheet.headers}
        name = f"Columna {n}"
        while name.strip().lower() in existing:
            n += 1
            name = f"Columna {n}"
        sheet.headers.append(name)
        sheet.column_formats[name] = "text"
        for row in sheet.rows:
            row.append("")
        self.chart_cache.clear()
        self.render()

    def sheet_remove_column(self, sheet: SheetModel) -> None:
        if len(sheet.headers) <= 1:
            return
        removed = sheet.headers.pop()
        sheet.column_formats.pop(removed, None)
        for row in sheet.rows:
            if row:
                row.pop()
        removed_idx = len(sheet.headers)
        if sheet.chart is not None:
            if sheet.chart.category_col is not None and sheet.chart.category_col >= removed_idx:
                sheet.chart.category_col = 0
            sheet.chart.series_cols = [c for c in sheet.chart.series_cols if c < removed_idx]
        self.chart_cache.clear()
        self.render()

    # -- gráfico de hoja ---------------------------------------------------------

    def create_sheet_chart(self, sheet: SheetModel, e: Any = None) -> None:
        if len(sheet.headers) < 1:
            self.notify("Añade al menos una columna de datos.", "error")
            return
        cat_col = 0
        numeric = [c for c in sheet.numeric_columns() if c != cat_col and c < len(sheet.headers)]
        if not numeric:
            numeric = [c for c in range(1, len(sheet.headers))][:2]
        if not numeric:
            self.notify("Añade una segunda columna con importes o cantidades para poder graficar.", "error")
            return
        title = f"{sheet.headers[numeric[0]]} por {sheet.headers[cat_col]}"
        sheet.chart = ChartSpec(
            chart_type="bar",
            title=title,
            category_col=cat_col,
            series_cols=numeric,
        ).normalized()
        self.chart_cache.clear()
        self.notify("Gráfico creado. Elige tipo, columnas y series.", "ok")

    def remove_sheet_chart(self, sheet: SheetModel, e: Any = None) -> None:
        sheet.chart = None
        self.chart_cache.clear()
        self.notify("Gráfico quitado de la hoja.", "info")

    def set_sheet_chart_type(self, sheet: SheetModel, value: str) -> None:
        if sheet.chart is None:
            return
        sheet.chart.chart_type = value if value in CHART_TYPES else "bar"
        if sheet.chart.chart_type in ("pie", "doughnut"):
            sheet.chart.stacked = False
        self.chart_cache.clear()
        self.render()

    def set_sheet_chart_stacked(self, sheet: SheetModel, value: Any) -> None:
        if sheet.chart is None:
            return
        sheet.chart.stacked = bool(value)
        self.chart_cache.clear()
        self.render()

    def set_sheet_chart_category(self, sheet: SheetModel, value: str) -> None:
        if sheet.chart is None:
            return
        try:
            idx = int(value)
        except (TypeError, ValueError):
            return
        if 0 <= idx < len(sheet.headers):
            sheet.chart.category_col = idx
            sheet.chart.series_cols = [c for c in sheet.chart.series_cols if c != idx]
        self.chart_cache.clear()
        self.render()

    def toggle_sheet_series(self, sheet: SheetModel, col_idx: int) -> None:
        if sheet.chart is None:
            return
        if sheet.chart.category_col is None:
            sheet.chart.category_col = 0
        if col_idx == sheet.chart.category_col:
            return
        cols = list(sheet.chart.series_cols)
        if col_idx in cols:
            cols = [c for c in cols if c != col_idx]
        else:
            cols.append(col_idx)
        sheet.chart.series_cols = sorted(cols)
        self.chart_cache.clear()
        self.render()

    # -- página Excel ------------------------------------------------------------

    def clear_sheet_cells(self, sheet: SheetModel) -> None:
        sheet.rows = [["" for _ in sheet.headers] for _ in sheet.rows]
        sheet.total_rows = []
        self.chart_cache.clear()
        self.notify("Celdas de la hoja vaciadas.", "info")

    def build_excel(self) -> list[Any]:
        U = self.U
        disabled = bool(self.busy)
        controls: list[Any] = [
            self.page_header(
                "Excel y datos",
                "Hojas con fórmulas reales (=SUM, =AVERAGE, =IFERROR…), formatos de número, totales y gráficos nativos.",
            )
        ]
        sheet = self.active_sheet_model()
        if sheet is None:
            controls.append(
                self.card(
                    ft.Column(
                        [
                            ft.Icon(ft.Icons.TABLE_CHART, size=38, color=U["muted"]),
                            ft.Text("Este documento no tiene hojas de cálculo.", size=15, weight=ft.FontWeight.W_600, color=U["text"]),
                            ft.Text(
                                "Crea una hoja para presupuestos, escenarios o seguimiento. Se exportará como libro .xlsx con fórmulas y gráficos nativos; "
                                "también aparece en el informe Word/PDF.",
                                size=12,
                                color=U["muted"],
                                text_align=ft.TextAlign.CENTER,
                            ),
                            self.btn("Crear primera hoja", ft.Icons.ADD, self.add_sheet, "primary", disabled=disabled),
                        ],
                        horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                        spacing=8,
                    ),
                    padding=28,
                )
            )
            return controls

        # Barra de hojas
        sheet_pills = [
            self.pill(s.name, i == self.active_sheet, lambda e, idx=i: self.select_sheet(idx), ft.Icons.TABLE_CHART)
            for i, s in enumerate(self.doc.sheets)
        ]
        controls.append(
            self.card(
                ft.Column(
                    [
                        ft.Row(
                            sheet_pills
                            + [
                                self.pill("Añadir hoja", False, self.add_sheet, ft.Icons.ADD),
                            ],
                            spacing=8,
                            wrap=True,
                            vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        ),
                        ft.Text(
                            "Fórmulas con la sintaxis internacional de Excel: =SUM(B2:B6), =AVERAGE(B2:B6), =MAX(D2:D7), =B2*1.21, =IFERROR(F2/D2,0). "
                            "Funciones: SUM, AVERAGE, MIN, MAX, COUNT, IFERROR, operadores + - * / ^ y paréntesis; referencias tipo B2 o rangos B2:B6. "
                            "Excel en español las muestra como SUMA, PROMEDIO, etc. al abrir el archivo.",
                            size=11.5,
                            color=U["muted"],
                        ),
                    ],
                    spacing=8,
                ),
                padding=14,
                bg=U["surface_alt"],
            )
        )

        # Datos de la hoja
        name_change, name_blur, name_submit = self._sheet_name_change(sheet)
        meta = self.card(
            ft.Column(
                [
                    ft.Row(
                        [
                            self.text_field("Nombre de la hoja (pestaña)", sheet.name, name_change, on_blur=name_blur, on_submit=name_submit, width=230),
                            self.text_field(
                                "Título de la hoja",
                                sheet.title,
                                lambda e, s=sheet: setattr(s, "title", e.control.value or ""),
                                hint="Se usa en Word/PDF y como título del gráfico",
                                expand=2,
                            ),
                            self.btn("Eliminar hoja", ft.Icons.DELETE_OUTLINE, lambda e, i=self.active_sheet: self.ask_delete_sheet(i), "outline_danger", disabled=disabled),
                        ],
                        spacing=10,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                    self.text_field(
                        "Subtítulo de la hoja (opcional)",
                        sheet.subtitle,
                        lambda e, s=sheet: setattr(s, "subtitle", e.control.value or ""),
                        hint="Ej.: Escenario base · cifras en euros",
                    ),
                ],
                spacing=10,
            ),
            padding=14,
        )
        controls.append(meta)

        # Rejilla
        try:
            computed = evaluate_sheet(sheet)
        except Exception:
            computed = [[None] * len(sheet.headers) for _ in sheet.rows]
        formats = [sheet.column_formats.get(h, "text") for h in sheet.headers]

        def col_width(c: int) -> float:
            return 210 if c == 0 else 136

        grid_rows: list[Any] = []
        # Letras de columna estilo Excel (A, B, C...)
        col_letter_cells: list[Any] = [
            ft.Container(
                width=42,
                height=26,
                bgcolor=U["surface_alt"],
                border=ft.Border.all(1, U["border"]),
                alignment=ft.Alignment.CENTER,
                content=ft.Text("", size=11, color=U["muted"]),
            )
        ]
        for c in range(len(sheet.headers)):
            col_letter_cells.append(
                ft.Container(
                    width=col_width(c),
                    height=26,
                    bgcolor=U["surface_alt"],
                    border=ft.Border.all(1, U["border"]),
                    alignment=ft.Alignment.CENTER,
                    content=ft.Text(index_to_col(c), size=11, weight=ft.FontWeight.BOLD, color=U["muted"]),
                )
            )
        grid_rows.append(ft.Row(col_letter_cells, spacing=0, vertical_alignment=ft.CrossAxisAlignment.CENTER))

        # Fila 1: Cabeceras
        header_cells: list[Any] = [
            ft.Container(
                width=42,
                height=38,
                bgcolor=U["surface_alt"],
                border=ft.Border.all(1, U["border"]),
                alignment=ft.Alignment.CENTER,
                content=ft.Text("1", size=11, weight=ft.FontWeight.BOLD, color=U["muted"]),
            )
        ]
        for c, header in enumerate(sheet.headers):
            initial = header
            on_change, on_blur = self._sheet_header_handlers(sheet, c, initial)
            header_cells.append(
                ft.TextField(
                    value=header,
                    on_change=on_change,
                    on_blur=on_blur,
                    width=col_width(c),
                    dense=True,
                    text_size=12,
                    content_padding=ft.Padding.symmetric(horizontal=8, vertical=8),
                    border=self.input_border(0),
                    filled=True,
                    bgcolor=self.tint(U["primary"], 0.88),
                    color=U["text"],
                    hint_text=f"Columna {c + 1}",
                    hint_style=ft.TextStyle(size=11, color=U["muted"]),
                    text_style=ft.TextStyle(size=12, color=U["text"], weight=ft.FontWeight.BOLD),
                )
            )
        grid_rows.append(ft.Row(header_cells, spacing=0, vertical_alignment=ft.CrossAxisAlignment.START))

        for r, row in enumerate(sheet.rows):
            is_total = r in sheet.total_rows
            row_cells: list[Any] = [
                ft.Container(
                    width=42,
                    bgcolor=U["surface_alt"],
                    border=ft.Border.all(1, U["border"]),
                    padding=ft.Padding.symmetric(vertical=4),
                    alignment=ft.Alignment.CENTER,
                    content=ft.Column(
                        [
                            ft.Text(f"{r + 2}", size=11, color=U["muted"], weight=ft.FontWeight.W_600),
                            ft.Checkbox(
                                value=is_total,
                                on_change=lambda e, ri=r, s=sheet: self.toggle_total_row(s, ri, bool(e.control.value)),
                                tooltip="Marcar como fila de totales",
                                active_color=U["primary"],
                                width=22,
                                height=20,
                            ),
                        ],
                        spacing=0,
                        horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                )
            ]
            for c in range(len(sheet.headers)):
                raw = row[c] if c < len(row) else ""
                fmt = formats[c] if c < len(formats) else "text"
                value = computed[r][c] if r < len(computed) and c < len(computed[r]) else None
                try:
                    display = cell_display(value, fmt)
                except Exception:
                    display = ""
                is_formula = raw.strip().startswith("=")
                show_helper = bool(display) and (is_formula or display != raw.strip())
                is_error = is_formula and display.startswith("#")
                kwargs: dict[str, Any] = dict(
                    value=raw,
                    on_change=self._sheet_cell_change(sheet, r, c),
                    width=col_width(c),
                    dense=True,
                    text_size=12,
                    content_padding=ft.Padding.symmetric(horizontal=8, vertical=7),
                    border=self.input_border(0),
                    filled=True,
                    bgcolor=(self.tint(U["warning"], 0.82) if is_total else U["input_bg"]),
                    color=U["text"],
                    hint_text="",
                    text_style=ft.TextStyle(size=12, color=U["text"], font_family="Consolas" if is_formula else None, weight=ft.FontWeight.BOLD if is_total else ft.FontWeight.NORMAL),
                )
                if show_helper:
                    kwargs["helper"] = display
                    kwargs["helper_style"] = ft.TextStyle(size=10, color=U["danger"] if is_error else U["primary"])
                row_cells.append(ft.TextField(**kwargs))
            grid_rows.append(ft.Row(row_cells, spacing=0, vertical_alignment=ft.CrossAxisAlignment.START))

        grid = ft.Row(
            scroll=ft.ScrollMode.AUTO,
            controls=[ft.Column(grid_rows, spacing=0)],
        )
        grid_buttons = ft.Row(
            [
                self.btn("Añadir fila", ft.Icons.ADD, lambda e, s=sheet: self.sheet_add_row(s), "outline"),
                self.btn("Añadir columna", ft.Icons.ADD, lambda e, s=sheet: self.sheet_add_column(s), "outline"),
                self.btn("Quitar última fila", ft.Icons.REMOVE, lambda e, s=sheet: self.sheet_remove_row(s), "outline", disabled=not sheet.rows),
                self.btn("Quitar última columna", ft.Icons.REMOVE, lambda e, s=sheet: self.sheet_remove_column(s), "outline", disabled=len(sheet.headers) <= 1),
                self.btn("Recalcular", ft.Icons.CALCULATE, self.recalc_sheet, "tonal"),
                self.btn("Limpiar celdas", ft.Icons.DELETE_SWEEP, lambda e, s=sheet: self.clear_sheet_cells(s), "outline_danger", disabled=not sheet.rows),
            ],
            spacing=8,
            wrap=True,
        )
        controls.append(
            self.card(
                ft.Column(
                    [
                        ft.Row(
                            [
                                ft.Text("Rejilla editable", size=15.5, weight=ft.FontWeight.BOLD, color=U["text"], expand=True),
                                ft.Text("Debajo de cada celda con fórmula o formato se muestra el resultado calculado.", size=11.5, color=U["muted"]),
                            ],
                            spacing=8,
                            vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        ),
                        grid,
                        grid_buttons,
                        ft.Text(
                            "La casilla junto al número de fila marca la fila como «Totales»: se resalta en la rejilla y en Excel, y queda fuera de los gráficos.",
                            size=11,
                            color=U["muted"],
                        ),
                    ],
                    spacing=10,
                )
            )
        )

        # Formatos por columna
        format_rows: list[Any] = []
        for c, header in enumerate(sheet.headers):
            fmt = sheet.column_formats.get(header, "text")
            format_rows.append(
                ft.Row(
                    [
                        ft.Container(
                            width=220,
                            content=ft.Text(f"{header or f'Columna {c + 1}'}", size=12, weight=ft.FontWeight.W_600, color=U["text"], max_lines=1, overflow=ft.TextOverflow.ELLIPSIS),
                        ),
                        self.dropdown(
                            "Formato",
                            [(k, SHEET_FORMAT_LABELS[k]) for k in SHEET_FORMATS],
                            fmt,
                            lambda e, s=sheet, ci=c: self.set_column_format(s, ci, e.control.value or "text"),
                            width=170,
                        ),
                    ],
                    spacing=10,
                    vertical_alignment=ft.CrossAxisAlignment.CENTER,
                )
            )
        controls.append(
            self.card(
                ft.Column(
                    [
                        ft.Text("Formato de número por columna", size=15.5, weight=ft.FontWeight.BOLD, color=U["text"]),
                        ft.Text("Se aplica en la vista previa, en Word/PDF y como formato nativo de celda en Excel.", size=11.5, color=U["muted"]),
                        ft.Row(format_rows, wrap=True, spacing=18, run_spacing=8),
                    ],
                    spacing=8,
                )
            )
        )

        # Gráfico de la hoja
        controls.append(self._sheet_chart_card(sheet))
        return controls

    def _sheet_chart_card(self, sheet: SheetModel) -> ft.Container:
        U = self.U
        disabled = bool(self.busy)
        chart = sheet.chart
        if chart is None:
            return self.card(
                ft.Column(
                    [
                        ft.Row(
                            [
                                ft.Icon(ft.Icons.INSERT_CHART, size=20, color=U["primary"]),
                                ft.Text("Gráfico nativo de la hoja", size=15.5, weight=ft.FontWeight.BOLD, color=U["text"], expand=True),
                            ],
                            spacing=8,
                        ),
                        ft.Text(
                            "Crea un gráfico vinculado a los datos de esta hoja. Se recalcula con las fórmulas y se exporta como gráfico nativo de Excel "
                            "(y como imagen en Word y PDF).",
                            size=12,
                            color=U["muted"],
                        ),
                        ft.Row(
                            [
                                self.btn("Crear gráfico", ft.Icons.ADD_CHART, lambda e, s=sheet: self.create_sheet_chart(s), "primary", disabled=disabled or len(sheet.headers) < 2),
                            ]
                        ),
                        *([] if len(sheet.headers) >= 2 else [ft.Text("Añade al menos dos columnas para poder graficar.", size=11.5, color=U["warning"])]),
                    ],
                    spacing=8,
                )
            )

        cat_col = chart.category_col if chart.category_col is not None and 0 <= chart.category_col < len(sheet.headers) else 0
        cat_options = [(str(i), h or f"Columna {i + 1}") for i, h in enumerate(sheet.headers)]
        type_opts = [(k, CHART_TYPE_LABELS[k]) for k in CHART_TYPES]
        controls_row = ft.Row(
            [
                self.dropdown(
                    "Tipo de gráfico",
                    type_opts,
                    chart.chart_type,
                    lambda e, s=sheet: self.set_sheet_chart_type(s, e.control.value or "bar"),
                    width=170,
                ),
                self.text_field(
                    "Título del gráfico (vacío = automático)",
                    chart.title,
                    lambda e, s=sheet: setattr(s.chart, "title", e.control.value or "") if s.chart is not None else None,
                    on_submit=self._rerender_handler,
                    expand=2,
                ),
                self.dropdown(
                    "Eje de categorías (etiquetas)",
                    cat_options,
                    str(cat_col),
                    lambda e, s=sheet: self.set_sheet_chart_category(s, e.control.value or "0"),
                    width=220,
                ),
                ft.Container(
                    content=ft.Checkbox(
                        label="Apilado",
                        value=bool(chart.stacked),
                        on_change=lambda e, s=sheet: self.set_sheet_chart_stacked(s, e.control.value),
                        active_color=U["primary"],
                        label_style=ft.TextStyle(size=12, color=U["text"]),
                        disabled=chart.chart_type in ("pie", "doughnut"),
                    ),
                    padding=ft.Padding.only(top=12),
                ),
            ],
            spacing=10,
            vertical_alignment=ft.CrossAxisAlignment.CENTER,
        )
        series_pills: list[Any] = []
        for c, h in enumerate(sheet.headers):
            if c == cat_col:
                continue
            active = c in chart.series_cols
            series_pills.append(
                self.pill(
                    h or f"Columna {c + 1}",
                    active,
                    lambda e, s=sheet, ci=c: self.toggle_sheet_series(s, ci),
                    ft.Icons.INSERT_CHART if active else None,
                )
            )
        if not series_pills:
            series_pills.append(ft.Text("Añade más columnas a la hoja para elegir series.", size=11.5, color=U["warning"]))

        preview = self.chart_preview_box(
            self.sheet_chart_preview_uri(sheet),
            "Marca al menos una columna como serie y elige un eje de categorías con datos para ver la vista previa.",
        )
        return self.card(
            ft.Column(
                [
                    ft.Row(
                        [
                            ft.Icon(ft.Icons.INSERT_CHART, size=20, color=U["primary"]),
                            ft.Text("Gráfico nativo de la hoja", size=15.5, weight=ft.FontWeight.BOLD, color=U["text"], expand=True),
                            self.btn("Actualizar vista previa", ft.Icons.REFRESH, self._rerender_handler, "text"),
                            self.btn("Quitar gráfico", ft.Icons.DELETE_OUTLINE, lambda e, s=sheet: self.remove_sheet_chart(s), "outline_danger", disabled=disabled),
                        ],
                        spacing=8,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                    controls_row,
                    ft.Row(
                        [
                            ft.Text("Columnas como series:", size=12, weight=ft.FontWeight.W_600, color=U["muted"]),
                            *series_pills,
                        ],
                        spacing=8,
                        wrap=True,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                    preview,
                    ft.Text(
                        "Las filas marcadas como «Totales» no entran en el gráfico. El gráfico usa el mismo cálculo de fórmulas que ves en la rejilla.",
                        size=11,
                        color=U["muted"],
                    ),
                ],
                spacing=10,
            )
        )

    # -- Exportar ---------------------------------------------------------------

    def build_export(self) -> list[Any]:
        U = self.U
        doc = self.doc
        st = doc.stats()
        pal = self.palette
        disabled = bool(self.busy)
        controls: list[Any] = [
            self.page_header(
                "Exportar",
                "Genera archivos editables de verdad: PowerPoint, Word, Excel, PDF informe y PDF diapositivas.",
            )
        ]

        # Resumen
        summary = self.card(
            ft.Column(
                [
                    ft.Row(
                        [
                            ft.Text(doc.title or "Documento sin título", size=17, weight=ft.FontWeight.BOLD, color=U["text"], expand=True, max_lines=2, overflow=ft.TextOverflow.ELLIPSIS),
                            self.btn("Ver documento", ft.Icons.EDIT_NOTE, lambda e: self.go("editor"), "text"),
                        ],
                        spacing=8,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                    ft.Row(
                        [
                            self.stat_chip(st["sections"], "secciones"),
                            self.stat_chip(st["sheets"], "hojas"),
                            self.stat_chip(st["images"], "imágenes"),
                            self.stat_chip(st["tables"], "tablas"),
                            self.stat_chip(st["charts"], "gráficos"),
                        ],
                        wrap=True,
                        spacing=8,
                        run_spacing=8,
                    ),
                    ft.Text(
                        f"Paleta: {pal.name}  ·  Enfoque: {FOCUS_LABELS.get(doc.focus, doc.focus)}  ·  Tono: {TONE_LABELS.get(doc.tone, doc.tone)}"
                        + (f"  ·  Plantilla: {os.path.basename(doc.template_path)}" if doc.template_path else ""),
                        size=11.5,
                        color=U["muted"],
                    ),
                ],
                spacing=8,
            )
        )
        controls.append(summary)

        # Tarjetas de formato
        format_cards: list[Any] = []
        for key, meta in EXPORT_FORMATS.items():
            format_cards.append(
                ft.Container(
                    width=300,
                    bgcolor=U["surface_alt"],
                    border_radius=14,
                    padding=14,
                    border=ft.Border.all(1, U["border"]),
                    content=ft.Column(
                        [
                            ft.Row(
                                [
                                    ft.Container(
                                        width=38,
                                        height=38,
                                        bgcolor=self.tint(U["primary"], 0.84),
                                        border_radius=10,
                                        alignment=ft.Alignment.CENTER,
                                        content=ft.Icon(meta["icon"], size=20, color=U["primary"]),
                                    ),
                                    ft.Text(meta["title"], size=14, weight=ft.FontWeight.BOLD, color=U["text"], expand=True),
                                ],
                                spacing=10,
                            ),
                            ft.Text(meta["desc"], size=11.5, color=U["muted"]),
                            self.btn(
                                meta["button"],
                                ft.Icons.FILE_DOWNLOAD,
                                lambda e, k=key: self.page.run_task(self.export_format, k),
                                "primary",
                                disabled=disabled,
                                width=260,
                            ),
                        ],
                        spacing=8,
                    ),
                )
            )
        controls.append(
            ft.Column(
                [
                    ft.Text("Elige un formato", size=18, weight=ft.FontWeight.BOLD, color=U["text"]),
                    ft.Row(format_cards, wrap=True, spacing=12, run_spacing=12),
                ],
                spacing=10,
            )
        )

        # Paquete completo
        package_children: list[Any] = [
            ft.Row(
                [
                    ft.Container(
                        width=40,
                        height=40,
                        bgcolor=self.tint(U["accent"], 0.82),
                        border_radius=10,
                        alignment=ft.Alignment.CENTER,
                        content=ft.Icon(ft.Icons.FOLDER_ZIP, size=21, color=U["accent"]),
                    ),
                    ft.Column(
                        [
                            ft.Text("Paquete completo", size=15.5, weight=ft.FontWeight.BOLD, color=U["text"]),
                            ft.Text(
                                "Exporta los 5 archivos de una vez (.pptx, .docx, .xlsx y los dos PDF) a la carpeta que elijas.",
                                size=12,
                                color=U["muted"],
                            ),
                        ],
                        spacing=2,
                        expand=True,
                    ),
                    self.btn("Exportar paquete completo", ft.Icons.DRIVE_FILE_MOVE, lambda e: self.page.run_task(self.export_package), "tonal", disabled=disabled),
                ],
                spacing=12,
                vertical_alignment=ft.CrossAxisAlignment.CENTER,
            )
        ]
        if self.last_export_folder:
            folder = self.last_export_folder
            package_children.append(
                ft.Row(
                    [
                        ft.Icon(ft.Icons.FOLDER, size=16, color=U["muted"]),
                        ft.Text(f"Última carpeta usada: {folder}", size=11.5, color=U["muted"], expand=True, max_lines=1, overflow=ft.TextOverflow.ELLIPSIS),
                        self.btn("Abrir carpeta", ft.Icons.OPEN_IN_BROWSER, lambda e, p=folder: self.open_folder(p), "text"),
                    ],
                    spacing=8,
                    vertical_alignment=ft.CrossAxisAlignment.CENTER,
                )
            )
        controls.append(self.card(ft.Column(package_children, spacing=8)))

        # Historial
        if self.export_history:
            rows: list[Any] = []
            for item in self.export_history[:12]:
                meta = EXPORT_FORMATS.get(item["fmt"], {})
                rows.append(
                    ft.Container(
                        bgcolor=U["surface_alt"],
                        border_radius=10,
                        padding=ft.Padding.symmetric(horizontal=12, vertical=8),
                        border=ft.Border.all(1, U["border"]),
                        content=ft.Row(
                            [
                                ft.Icon(meta.get("icon", ft.Icons.INSERT_DRIVE_FILE), size=18, color=U["primary"]),
                                ft.Column(
                                    [
                                        ft.Text(item["name"], size=12.5, weight=ft.FontWeight.W_600, color=U["text"], max_lines=1, overflow=ft.TextOverflow.ELLIPSIS),
                                        ft.Text(
                                            f"{item.get('time', '')}  ·  {fmt_size(item.get('size', 0))}  ·  {item.get('path', '')}",
                                            size=10.5,
                                            color=U["muted"],
                                            max_lines=1,
                                            overflow=ft.TextOverflow.ELLIPSIS,
                                        ),
                                    ],
                                    spacing=1,
                                    expand=True,
                                ),
                                self.icon_btn(
                                    ft.Icons.OPEN_IN_NEW,
                                    lambda e, p=item.get("path", ""): self.open_file(p),
                                    "Abrir archivo",
                                    color=U["primary"],
                                    icon_size=19,
                                ),
                                self.icon_btn(
                                    ft.Icons.FOLDER_OPEN,
                                    lambda e, p=item.get("path", ""): self.open_folder(p),
                                    "Mostrar en la carpeta",
                                    color=U["muted"],
                                    icon_size=19,
                                ),
                            ],
                            spacing=8,
                            vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        ),
                    )
                )
            controls.append(
                self.card(
                    ft.Column(
                        [
                            ft.Row(
                                [
                                    ft.Text("Exportaciones de esta sesión", size=15.5, weight=ft.FontWeight.BOLD, color=U["text"], expand=True),
                                    self.btn("Limpiar historial", ft.Icons.CLEANING_SERVICES, self.clear_history, "text"),
                                ],
                                spacing=8,
                                vertical_alignment=ft.CrossAxisAlignment.CENTER,
                            ),
                            *rows,
                            ft.Text(
                                "El historial solo existe en esta sesión: al cerrar la app se borra junto con los archivos temporales. "
                                "Los archivos exportados a tus carpetas no se tocan.",
                                size=11,
                                color=U["muted"],
                            ),
                        ],
                        spacing=6,
                    )
                )
            )
        return controls

    def clear_history(self, e: Any = None) -> None:
        self.export_history = []
        self.notify("Historial de exportaciones vaciado.", "info")

    def open_file(self, path: str) -> None:
        if not path or not os.path.exists(path):
            self.notify("El archivo ya no existe en esa ruta.", "error")
            return
        try:
            os.startfile(path)  # type: ignore[attr-defined]
        except Exception as exc:
            self.notify(f"No se pudo abrir el archivo: {str(exc)[:140]}", "error")

    def open_folder(self, path: str) -> None:
        if not path:
            return
        target = path if os.path.isdir(path) else os.path.dirname(path)
        if not os.path.isdir(target):
            self.notify("La carpeta ya no existe.", "error")
            return
        try:
            subprocess.Popen(["explorer", "/select,", os.path.normpath(path if os.path.isfile(path) else target)])
        except Exception:
            try:
                os.startfile(target)  # type: ignore[attr-defined]
            except Exception as exc:
                self.notify(f"No se pudo abrir la carpeta: {str(exc)[:140]}", "error")

    def _export_sync(self, fmt: str, path: str) -> str:
        if fmt == "pptx":
            from core.pptx_builder import build_pptx

            return build_pptx(self.doc, path, self.session_dir)
        if fmt == "docx":
            from core.docx_builder import build_docx

            return build_docx(self.doc, path, self.session_dir)
        if fmt == "xlsx":
            from core.xlsx_builder import build_xlsx

            return build_xlsx(self.doc, path)
        if fmt == "pdf_report":
            from core.pdf_exporter import export_pdf

            return export_pdf(self.doc, path, mode="report", session_dir=self.session_dir)
        if fmt == "pdf_slides":
            from core.pdf_exporter import export_pdf

            return export_pdf(self.doc, path, mode="slides", session_dir=self.session_dir)
        raise ValueError(f"Formato no soportado: {fmt}")

    async def export_to(self, fmt: str, path: str, notify: bool = True) -> bool:
        """Exporta a una ruta concreta (sin diálogo). La usan la UI y el modo smoke."""
        if fmt not in EXPORT_FORMATS:
            return False
        meta = EXPORT_FORMATS[fmt]
        self.busy = f"Exportando {meta['title']}..."
        self.toast = None
        self.render()
        await asyncio.sleep(0.05)
        try:
            out = await asyncio.to_thread(self._export_sync, fmt, path)
        except Exception as exc:
            self.busy = None
            if notify:
                self.notify(f"No se pudo exportar {meta['title']}: {str(exc)[:220]}", "error")
            else:
                self.render_safe()
            return False
        self.busy = None
        out = str(out or path)
        size = os.path.getsize(out) if os.path.exists(out) else 0
        self.export_history.insert(
            0,
            {
                "fmt": fmt,
                "label": meta["title"],
                "name": os.path.basename(out),
                "path": out,
                "size": size,
                "time": time.strftime("%H:%M:%S"),
            },
        )
        self.last_export_folder = os.path.dirname(os.path.abspath(out))
        if notify:
            self.notify(f"{meta['title']} exportado: {os.path.basename(out)} ({fmt_size(size)}).", "ok")
        return True

    async def export_format(self, fmt: str) -> None:
        if self.busy or fmt not in EXPORT_FORMATS:
            return
        meta = EXPORT_FORMATS[fmt]
        filename = export_filename(self.doc, meta["ext"], meta["suffix"])
        try:
            picked = await self.file_picker.save_file(
                dialog_title=f"Guardar {meta['title']}",
                file_name=filename,
                file_type=ft.FilePickerFileType.CUSTOM,
                allowed_extensions=[meta["ext"]],
            )
        except Exception as exc:
            self.notify(f"No se pudo abrir el diálogo de guardado: {str(exc)[:140]}", "error")
            return
        if not picked:
            return
        path = ensure_ext(str(picked), meta["ext"])
        await self.export_to(fmt, path)

    async def export_package(self) -> None:
        if self.busy:
            return
        try:
            folder = await self.file_picker.get_directory_path(dialog_title="Elige la carpeta para el paquete completo")
        except Exception as exc:
            self.notify(f"No se pudo abrir el selector de carpeta: {str(exc)[:140]}", "error")
            return
        if not folder:
            return
        await self.export_package_to(folder)

    async def export_package_to(self, folder: str) -> tuple[int, list[str]]:
        os.makedirs(folder, exist_ok=True)
        ok = 0
        errors: list[str] = []
        for fmt, meta in EXPORT_FORMATS.items():
            path = os.path.join(folder, export_filename(self.doc, meta["ext"], meta["suffix"]))
            success = await self.export_to(fmt, path, notify=False)
            if success:
                ok += 1
            else:
                errors.append(meta["title"])
        if errors:
            self.notify(f"Paquete exportado con avisos: {ok} de {len(EXPORT_FORMATS)} archivos. Fallaron: {', '.join(errors)}.", "error")
        else:
            self.notify(f"Paquete completo exportado: {ok} archivos en {folder}", "ok")
        return ok, errors

    # -- Modo smoke (prueba automática sin diálogos) ----------------------------

    async def smoke(self) -> None:
        """Recorre todas las páginas, genera, edita y exporta a una carpeta temporal."""
        import shutil

        failures: list[str] = []
        results: list[str] = []

        def log(msg: str) -> None:
            print(msg, flush=True)

        def ok(msg: str) -> None:
            results.append(msg)
            log(f"[OK] {msg}")

        def fail(name: str, exc: BaseException) -> None:
            failures.append(f"{name}: {exc}")
            log(f"[FAIL] {name}: {exc}")
            traceback.print_exc()

        out_dir = Path(tempfile.gettempdir()) / "docustudio_smoke"
        shutil.rmtree(out_dir, ignore_errors=True)
        out_dir.mkdir(parents=True, exist_ok=True)
        log(f"Smoke dir: {out_dir}")
        log(f"Session dir: {self.session_dir}")

        # 1 · Render de todas las páginas y pestañas
        for dark in (False, True):
            self.dark = dark
            for nav in ("crear", "editor", "texto", "media", "excel", "export"):
                self.nav = nav
                try:
                    self.render()
                    ok(f"render {nav} dark={dark}")
                except Exception as exc:
                    fail(f"render {nav} dark={dark}", exc)
        self.dark = False
        self.nav = "media"
        for tab in ("extraer", "fotos", "mermaid"):
            self.media_tab = tab
            try:
                self.render()
                ok(f"render media/{tab}")
            except Exception as exc:
                fail(f"render media/{tab}", exc)
        self.media_tab = "extraer"

        # 2 · Generación manual y en blanco
        self.form = dict(DEMO_FORM)
        self.nav = "crear"
        try:
            await self.generate()
            if not self.doc.sections:
                raise AssertionError("el documento manual no tiene secciones")
            ok(f"generate manual: {self.doc.stats()}")
        except Exception as exc:
            fail("generate manual", exc)
        try:
            await self.generate(blank=True)
            ok(f"generate blank: {self.doc.stats()}")
        except Exception as exc:
            fail("generate blank", exc)
        try:
            self.form = dict(DEMO_FORM)
            await self.generate()
            ok(f"generate pack (para exportar): {self.doc.stats()}")
        except Exception as exc:
            fail("generate pack", exc)

        # 3 · Editor: secciones, imagen local, anti-IA
        try:
            self.nav = "editor"
            before = len(self.doc.sections)
            for kind in ("content", "metrics", "table", "chart", "quote"):
                self.add_section_of_kind(kind)
            added = len(self.doc.sections) - before
            if added != 5:
                raise AssertionError(f"se esperaban 5 secciones nuevas y hay {added}")
            targets = [s for s in self.doc.sections if s.kind not in ("cover", "closing", "quote")]
            victim = targets[-1]
            self.duplicate_section(victim)
            self.delete_section(victim)
            self.move_section(1, 1)
            self.move_section(2, -1)
            self.expanded = {s.id for s in self.doc.sections}
            self.render()
            ok(f"editor: +5 secciones, duplicar/borrar/mover y render expandido ({len(self.doc.sections)} secciones)")
        except Exception as exc:
            fail("editor secciones", exc)
        try:
            from PIL import Image as PILImage

            sample = out_dir / "sample.png"
            pal = self.palette
            img = PILImage.new("RGB", (640, 400), normalize_hex(pal.primary))
            img.save(sample)
            local = media_extractor.import_local_image(str(sample), self.session_dir)
            target = self.target_section()
            if target is None:
                raise AssertionError("sin sección destino")
            target.image = local
            target.image_caption = "Imagen de prueba"
            uri = self.preview_uri(local)
            if not uri.startswith("data:image"):
                raise AssertionError("la vista previa de imagen no es un data URI")
            ok(f"media: imagen local importada y vista previa generada ({len(uri)} bytes base64)")
        except Exception as exc:
            fail("media imagen local", exc)
        try:
            sec = self.target_section()
            if sec is None:
                raise AssertionError("sin sección destino")
            sec.title = "Es crucial potenciar sinergias robustas"
            changes = ai_engine.apply_anti_ia(self.doc)
            issues = anti_ia.audit_document(self.doc)
            bad_left = anti_ia.find_banned(sec.title)
            if "crucial" in sec.title.lower() or bad_left:
                raise AssertionError(f"Anti-IA no limpió el título: {sec.title!r}")
            ok(f"anti-IA: {len(changes)} cambios, título limpio «{sec.title}», auditoría={len(issues)} avisos")
        except Exception as exc:
            fail("anti-IA", exc)

        try:
            self.nav = "texto"
            self.load_texto_example()
            self.set_texto_mode("executive")
            before_sec = len(self.doc.sections)
            self.send_texto_to_doc()
            if len(self.doc.sections) != before_sec + 1:
                raise AssertionError("send_texto_to_doc no añadió la sección")
            if anti_ia.find_banned(self.texto_output):
                raise AssertionError("texto_output aún contiene clichés")
            ok(f"texto & anti-IA: ejemplo procesado en modo ejecutivo y añadido al documento")
        except Exception as exc:
            fail("texto & anti-IA", exc)

        # 4 · Excel
        try:
            self.nav = "excel"
            if not self.doc.sheets:
                self.add_sheet()
            sheet = self.active_sheet_model()
            if sheet is None:
                raise AssertionError("no hay hoja activa")
            ncols = len(sheet.headers)
            last = len(sheet.rows)
            formula_col = 1 if ncols >= 2 else 0
            letter = index_to_col(formula_col)
            sheet.rows.append(["Total"] + [""] * (ncols - 1))
            sheet.rows[last][formula_col] = f"=SUM({letter}2:{letter}{last + 1})"
            self.set_column_format(sheet, formula_col, "currency")
            self.toggle_total_row(sheet, last, True)
            try:
                computed = evaluate_sheet(sheet)
                shown = cell_display(computed[last][formula_col], "currency")
            except Exception as exc:
                raise AssertionError(f"evaluate_sheet falló: {exc}")
            if not shown or shown.startswith("#"):
                raise AssertionError(f"resultado inesperado de la fórmula {sheet.rows[last][formula_col]!r}: {shown!r}")
            if "€" not in shown:
                raise AssertionError(f"el formato de moneda no se aplicó: {shown!r}")
            self.sheet_add_row(sheet)
            self.sheet_add_column(sheet)
            self.sheet_remove_row(sheet)
            self.sheet_remove_column(sheet)
            self.create_sheet_chart(sheet)
            if sheet.chart is None:
                raise AssertionError("no se creó el gráfico de hoja")
            if sheet.chart.chart_type == "bar":
                self.set_sheet_chart_type(sheet, "line")
            self.set_sheet_chart_stacked(sheet, True)
            from core.charts import resolve_sheet_chart

            spec = resolve_sheet_chart(sheet)
            chart_uri = self.sheet_chart_preview_uri(sheet)
            self.render()
            ok(f"excel: hoja «{sheet.name}» {len(sheet.headers)}x{len(sheet.rows)}, fórmula={shown!r}, gráfico={bool(spec)}, preview={len(chart_uri)}")
            sheet2_count_before = len(self.doc.sheets)
            self.add_sheet()
            self.delete_sheet(len(self.doc.sheets) - 1)
            self.active_sheet = 0
            self.render()
            ok(f"excel: añadir/eliminar hoja ({sheet2_count_before} -> {len(self.doc.sheets)})")
        except Exception as exc:
            fail("excel", exc)

        # 5 · Exportaciones individuales
        exported: list[tuple[str, str]] = []
        for fmt, meta in EXPORT_FORMATS.items():
            try:
                fname = export_filename(self.doc, meta["ext"], meta["suffix"])
                path = str(out_dir / fname)
                success = await self.export_to(fmt, path, notify=False)
                if not success:
                    raise AssertionError("export_to devolvió False")
                size = os.path.getsize(path)
                if size <= 0:
                    raise AssertionError("archivo vacío")
                exported.append((fmt, path))
                ok(f"export {fmt}: {fname} ({fmt_size(size)})")
            except Exception as exc:
                fail(f"export {fmt}", exc)

        # 6 · Paquete completo
        try:
            pkg_dir = out_dir / "paquete"
            count, errors = await self.export_package_to(str(pkg_dir))
            if errors or count != len(EXPORT_FORMATS):
                raise AssertionError(f"paquete incompleto: {count}/{len(EXPORT_FORMATS)} errores={errors}")
            files = sorted(p.name for p in pkg_dir.iterdir())
            ok(f"paquete completo: {count} archivos -> {', '.join(files)}")
        except Exception as exc:
            fail("paquete completo", exc)

        # 7 · Extractor sobre los archivos exportados
        for fmt, path in exported:
            if fmt in ("pdf_slides",):
                continue
            try:
                res = await asyncio.to_thread(media_extractor.extract_from_file, path, self.session_dir)
                ok(f"extractor sobre {os.path.basename(path)}: {res.summary()}")
            except Exception as exc:
                fail(f"extractor sobre {fmt}", exc)

        # 8 · Historial y estado final
        try:
            self.nav = "export"
            self.render()
            ok(f"export page con historial: {len(self.export_history)} entradas, busy={self.busy}")
        except Exception as exc:
            fail("export page historial", exc)

        status = "OK" if not failures else "FAILED"
        log("")
        log(f"SMOKE RESULT: {status} · {len(results)} comprobaciones OK · {len(failures)} fallos")
        for item in failures:
            log(f"  - {item}")

        # Cierre garantizado: ventana + temporizador de respaldo
        code = 0 if not failures else 1
        timer = threading.Timer(6.0, os._exit, (code,))
        timer.daemon = True
        timer.start()
        await self._shutdown()


def main(page: ft.Page) -> None:
    page.title = APP_NAME
    page.padding = ft.Padding.all(0)
    page.spacing = 0
    page.theme_mode = ft.ThemeMode.LIGHT
    page.theme = ft.Theme(color_scheme_seed=UI_LIGHT["primary"], use_material3=True)
    page.dark_theme = ft.Theme(color_scheme_seed=UI_DARK["primary"], use_material3=True)
    page.bgcolor = UI_LIGHT["bg"]
    try:
        page.window.width = 1420
        page.window.height = 920
        page.window.min_width = 1120
        page.window.min_height = 720
        res = page.window.center()
        if inspect.isawaitable(res):
            try:
                res.close()  # type: ignore[union-attr]
            except Exception:
                pass
    except Exception:
        pass
    app = App(page)
    page.on_close = app.on_page_close
    app.render()
    if "--smoke" in sys.argv or os.environ.get("DOCUSTUDIO_SMOKE", "").strip().lower() in ("1", "true", "yes"):
        page.run_task(app.smoke)


if __name__ == "__main__":
    ft.run(main)
