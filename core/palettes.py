"""Paletas visuales de DocuStudio Pro.

Cada paleta define colores para diapositivas (fondo propio), documentos impresos
(variante `print_palette` sobre papel blanco) y gráficos. También se puede
derivar una paleta del tema XML de una plantilla .pptx o .docx.
"""

from __future__ import annotations

import colorsys
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, replace
from pathlib import Path


@dataclass(frozen=True)
class Palette:
    key: str
    name: str
    description: str
    is_dark: bool
    bg: str
    surface: str
    surface_alt: str
    primary: str
    accent: str
    text: str
    muted: str
    on_primary: str
    border: str
    chart_colors: tuple[str, ...]
    title_font: str
    body_font: str
    mono_font: str = "Consolas"

    def to_dict(self) -> dict:
        return {
            "key": self.key,
            "name": self.name,
            "is_dark": self.is_dark,
            "bg": self.bg,
            "surface": self.surface,
            "surface_alt": self.surface_alt,
            "primary": self.primary,
            "accent": self.accent,
            "text": self.text,
            "muted": self.muted,
            "on_primary": self.on_primary,
            "border": self.border,
            "chart_colors": list(self.chart_colors),
            "title_font": self.title_font,
            "body_font": self.body_font,
        }


# ---------------------------------------------------------------------------
# Utilidades de color
# ---------------------------------------------------------------------------


def normalize_hex(value: str, default: str = "#000000") -> str:
    if not isinstance(value, str):
        return default
    raw = value.strip().lstrip("#")
    if len(raw) == 8:  # AARRGGBB / RRGGBBAA: nos quedamos con los 6 últimos si son RGB
        raw = raw[-6:]
    if len(raw) == 3:
        raw = "".join(ch * 2 for ch in raw)
    if len(raw) != 6 or not re.fullmatch(r"[0-9a-fA-F]{6}", raw):
        return default
    return "#" + raw.upper()


def hex_to_rgb(color: str) -> tuple[int, int, int]:
    raw = normalize_hex(color).lstrip("#")
    return int(raw[0:2], 16), int(raw[2:4], 16), int(raw[4:6], 16)


def rgb_to_hex(rgb: tuple[float, float, float]) -> str:
    return "#%02X%02X%02X" % tuple(max(0, min(255, int(round(c)))) for c in rgb)


def mix(color_a: str, color_b: str, amount: float) -> str:
    """Mezcla `amount` (0..1) de color_b sobre color_a."""
    a = hex_to_rgb(color_a)
    b = hex_to_rgb(color_b)
    amount = max(0.0, min(1.0, amount))
    return rgb_to_hex(tuple(a[i] + (b[i] - a[i]) * amount for i in range(3)))


def darken(color: str, amount: float) -> str:
    return mix(color, "#000000", amount)


def lighten(color: str, amount: float) -> str:
    return mix(color, "#FFFFFF", amount)


def luminance(color: str) -> float:
    r, g, b = (c / 255.0 for c in hex_to_rgb(color))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def is_light(color: str) -> bool:
    return luminance(color) > 0.55


def contrast_text(background: str, light: str = "#FFFFFF", dark: str = "#0B1220") -> str:
    return dark if is_light(background) else light


def hsl_shift(color: str, saturation_scale: float = 1.0, lightness_delta: float = 0.0) -> str:
    r, g, b = (c / 255.0 for c in hex_to_rgb(color))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    s = max(0.0, min(1.0, s * saturation_scale))
    l = max(0.0, min(1.0, l + lightness_delta))
    nr, ng, nb = colorsys.hls_to_rgb(h, l, s)
    return rgb_to_hex((nr * 255, ng * 255, nb * 255))


# ---------------------------------------------------------------------------
# Paletas oficiales
# ---------------------------------------------------------------------------

PALETTES: list[Palette] = [
    Palette(
        key="ejecutivo_oscuro",
        name="Ejecutivo Oscuro",
        description="Fondo azul noche con acentos cian y ámbar. Para presentaciones con impacto.",
        is_dark=True,
        bg="#0B1220",
        surface="#131D33",
        surface_alt="#1B2942",
        primary="#38BDF8",
        accent="#F59E0B",
        text="#F8FAFC",
        muted="#9FB0C8",
        on_primary="#06131F",
        border="#2B3D5C",
        chart_colors=("#38BDF8", "#F59E0B", "#A78BFA", "#34D399", "#FB7185", "#FBBF24"),
        title_font="Segoe UI",
        body_font="Segoe UI",
    ),
    Palette(
        key="minimalista_editorial",
        name="Minimalista Editorial",
        description="Papel cálido, tinta negra y terracota. Serif elegante para informes.",
        is_dark=False,
        bg="#FAF7F2",
        surface="#FFFFFF",
        surface_alt="#F1ECE4",
        primary="#1C1917",
        accent="#C2410C",
        text="#1C1917",
        muted="#78716C",
        on_primary="#FFFFFF",
        border="#DDD6CC",
        chart_colors=("#C2410C", "#1C1917", "#0F766E", "#B45309", "#57534E", "#9A3412"),
        title_font="Georgia",
        body_font="Calibri",
    ),
    Palette(
        key="corporativo_azul",
        name="Corporativo Azul",
        description="Azul clásico sobre blanco. Claro, sobrio y fácil de leer.",
        is_dark=False,
        bg="#FFFFFF",
        surface="#F1F5F9",
        surface_alt="#E7EEF8",
        primary="#1D4ED8",
        accent="#0284C7",
        text="#0F172A",
        muted="#64748B",
        on_primary="#FFFFFF",
        border="#D5DFED",
        chart_colors=("#1D4ED8", "#0EA5E9", "#6366F1", "#14B8A6", "#F59E0B", "#EF4444"),
        title_font="Segoe UI",
        body_font="Segoe UI",
    ),
    Palette(
        key="financiero_verde",
        name="Financiero Verde",
        description="Verde institucional con oro sobrio. Pensado para números y modelos.",
        is_dark=False,
        bg="#F7FBF8",
        surface="#FFFFFF",
        surface_alt="#E6F2EA",
        primary="#166534",
        accent="#A16207",
        text="#0E2A1C",
        muted="#4B7A61",
        on_primary="#FFFFFF",
        border="#CBE1D2",
        chart_colors=("#166534", "#CA8A04", "#0F766E", "#65A30D", "#B45309", "#047857"),
        title_font="Segoe UI",
        body_font="Segoe UI",
    ),
]

PALETTES_BY_KEY = {p.key: p for p in PALETTES}
PALETTES_BY_NAME = {p.name.lower(): p for p in PALETTES}


@dataclass(frozen=True)
class EditorialStyle:
    key: str
    name: str
    badge: str
    description: str
    palette: Palette
    numbered_sections: bool = False
    two_column_body: bool = False
    table_horizontal_only: bool = False
    right_align_numbers: bool = False
    highlight_totals: bool = False
    swiss_big_numbers: bool = False
    cover_style: str = "standard"  # standard | contrast | formal | split
    code_bg: str = "#F1F5F9"
    code_text: str = "#0F172A"


EDITORIAL_STYLES: list[EditorialStyle] = [
    EditorialStyle(
        key="informe_tecnico",
        name="Informe Técnico / Ing. Informática",
        badge="Destacado · Ingeniería",
        description="Secciones numeradas (1., 1.1), cajas técnicas, bloques de código monoespaciados y tablas limpias sin bordes verticales.",
        numbered_sections=True,
        table_horizontal_only=True,
        cover_style="formal",
        code_bg="#0F172A",
        code_text="#E2E8F0",
        palette=Palette(
            key="informe_tecnico",
            name="Informe Técnico / Ing. Informática",
            description="Azul acero y pizarra técnica con tipografía limpia y bloques de código.",
            is_dark=False,
            bg="#FFFFFF",
            surface="#F1F5F9",
            surface_alt="#E2E8F0",
            primary="#1E3A8A",
            accent="#0284C7",
            text="#0F172A",
            muted="#475569",
            on_primary="#FFFFFF",
            border="#CBD5E1",
            chart_colors=("#1E3A8A", "#0284C7", "#0F766E", "#6366F1", "#D97706", "#334155"),
            title_font="Segoe UI",
            body_font="Segoe UI",
            mono_font="Consolas",
        ),
    ),
    EditorialStyle(
        key="pitch_defensa",
        name="Pitch / Defensa de Proyecto",
        badge="Destacado · Alto impacto",
        description="Portada de contraste moderno, tarjetas grandes de métricas, bloques comparativos y diapositivas limpias.",
        numbered_sections=False,
        cover_style="contrast",
        code_bg="#0F172A",
        code_text="#E2E8F0",
        palette=Palette(
            key="pitch_defensa",
            name="Pitch / Defensa de Proyecto",
            description="Fondo azul noche con acentos cian y ámbar para defensas y pitches.",
            is_dark=True,
            bg="#0B1220",
            surface="#131D33",
            surface_alt="#1B2942",
            primary="#38BDF8",
            accent="#F59E0B",
            text="#F8FAFC",
            muted="#9FB0C8",
            on_primary="#06131F",
            border="#2B3D5C",
            chart_colors=("#38BDF8", "#F59E0B", "#A78BFA", "#34D399", "#FB7185", "#FBBF24"),
            title_font="Segoe UI",
            body_font="Segoe UI",
            mono_font="Consolas",
        ),
    ),
    EditorialStyle(
        key="academico_universidad",
        name="Académico / Universidad",
        badge="Entregas y tesis",
        description="Portada formal para asignatura, índice claro, bloques de lectura en 2 columnas y conclusiones destacadas.",
        numbered_sections=True,
        two_column_body=True,
        cover_style="formal",
        code_bg="#F5F5F4",
        code_text="#1C1917",
        palette=Palette(
            key="academico_universidad",
            name="Académico / Universidad",
            description="Azul marino institucional y burdeos académico sobre papel marfil.",
            is_dark=False,
            bg="#FCFBF7",
            surface="#F3F0E8",
            surface_alt="#E7E2D8",
            primary="#1E3A5F",
            accent="#881337",
            text="#1C1917",
            muted="#57534E",
            on_primary="#FFFFFF",
            border="#D6D3D1",
            chart_colors=("#1E3A5F", "#881337", "#0F766E", "#B45309", "#475569", "#7C2D12"),
            title_font="Georgia",
            body_font="Calibri",
            mono_font="Consolas",
        ),
    ),
    EditorialStyle(
        key="avance_sprint",
        name="Avance de Proyecto / Sprint",
        badge="Ágil / Seguimiento",
        description="Bloques de estado (Completado / En progreso / Bloqueos), hitos y próximos pasos.",
        numbered_sections=False,
        cover_style="split",
        code_bg="#0F172A",
        code_text="#E2E8F0",
        palette=Palette(
            key="avance_sprint",
            name="Avance de Proyecto / Sprint",
            description="Verde petróleo y ámbar ágil para reportes de avance e hitos.",
            is_dark=False,
            bg="#F8FAFC",
            surface="#EFF6FF",
            surface_alt="#E2E8F0",
            primary="#0F766E",
            accent="#D97706",
            text="#0F172A",
            muted="#475569",
            on_primary="#FFFFFF",
            border="#CBD5E1",
            chart_colors=("#0F766E", "#D97706", "#0284C7", "#16A34A", "#DC2626", "#64748B"),
            title_font="Segoe UI",
            body_font="Segoe UI",
            mono_font="Consolas",
        ),
    ),
    EditorialStyle(
        key="ejecutivo_corporativo",
        name="Ejecutivo / Corporativo",
        badge="Dirección",
        description="Portada dividida en dos tonos, tarjetas de KPIs y resumen orientado a toma de decisiones.",
        numbered_sections=False,
        cover_style="split",
        code_bg="#F1F5F9",
        code_text="#0F172A",
        palette=Palette(
            key="ejecutivo_corporativo",
            name="Ejecutivo / Corporativo",
            description="Azul corporativo sobre blanco, sobrio y orientado a decisiones.",
            is_dark=False,
            bg="#FFFFFF",
            surface="#F1F5F9",
            surface_alt="#E7EEF8",
            primary="#1D4ED8",
            accent="#0284C7",
            text="#0F172A",
            muted="#64748B",
            on_primary="#FFFFFF",
            border="#D5DFED",
            chart_colors=("#1D4ED8", "#0EA5E9", "#6366F1", "#14B8A6", "#F59E0B", "#EF4444"),
            title_font="Segoe UI",
            body_font="Segoe UI",
            mono_font="Consolas",
        ),
    ),
    EditorialStyle(
        key="financiero_presupuesto",
        name="Financiero / Presupuesto",
        badge="Finanzas y KPIs",
        description="Sobrio verde/pizarra, tablas numéricas alineadas a la derecha con resaltado de totales.",
        numbered_sections=False,
        right_align_numbers=True,
        highlight_totals=True,
        cover_style="split",
        code_bg="#ECFDF5",
        code_text="#0E2A1C",
        palette=Palette(
            key="financiero_presupuesto",
            name="Financiero / Presupuesto",
            description="Verde institucional y oro sobrio para presupuestos y modelos.",
            is_dark=False,
            bg="#F7FBF8",
            surface="#FFFFFF",
            surface_alt="#E6F2EA",
            primary="#166534",
            accent="#A16207",
            text="#0E2A1C",
            muted="#4B7A61",
            on_primary="#FFFFFF",
            border="#CBE1D2",
            chart_colors=("#166534", "#CA8A04", "#0F766E", "#65A30D", "#B45309", "#047857"),
            title_font="Segoe UI",
            body_font="Segoe UI",
            mono_font="Consolas",
        ),
    ),
    EditorialStyle(
        key="editorial_caso",
        name="Editorial / Caso de Estudio",
        badge="Revista suiza",
        description="Estilo revista suiza con numeración grande sutil y hallazgos clave.",
        numbered_sections=True,
        swiss_big_numbers=True,
        cover_style="standard",
        code_bg="#F1ECE4",
        code_text="#1C1917",
        palette=Palette(
            key="editorial_caso",
            name="Editorial / Caso de Estudio",
            description="Papel cálido, tinta negra y terracota con aire editorial.",
            is_dark=False,
            bg="#FAF7F2",
            surface="#FFFFFF",
            surface_alt="#F1ECE4",
            primary="#1C1917",
            accent="#C2410C",
            text="#1C1917",
            muted="#78716C",
            on_primary="#FFFFFF",
            border="#DDD6CC",
            chart_colors=("#C2410C", "#1C1917", "#0F766E", "#B45309", "#57534E", "#9A3412"),
            title_font="Georgia",
            body_font="Calibri",
            mono_font="Consolas",
        ),
    ),
    EditorialStyle(
        key="minimalista_blanco",
        name="Minimalista Blanco",
        badge="Limpio y aireado",
        description="Fondo blanco puro, acento neutro elegante y máximo espacio en blanco.",
        numbered_sections=False,
        table_horizontal_only=True,
        cover_style="standard",
        code_bg="#F4F4F5",
        code_text="#18181B",
        palette=Palette(
            key="minimalista_blanco",
            name="Minimalista Blanco",
            description="Blanco puro y grafito neutro con máximo espacio en blanco.",
            is_dark=False,
            bg="#FFFFFF",
            surface="#F8FAFC",
            surface_alt="#F1F5F9",
            primary="#18181B",
            accent="#52525B",
            text="#18181B",
            muted="#71717A",
            on_primary="#FFFFFF",
            border="#E4E4E7",
            chart_colors=("#18181B", "#52525B", "#0284C7", "#0F766E", "#A16207", "#94A3B8"),
            title_font="Segoe UI",
            body_font="Segoe UI",
            mono_font="Consolas",
        ),
    ),
]

STYLES_BY_KEY = {s.key: s for s in EDITORIAL_STYLES}
STYLES_BY_NAME = {s.name.lower(): s for s in EDITORIAL_STYLES}

# Ajustes de color para papel blanco (Word y PDF informe)
_PRINT_OVERRIDES: dict[str, dict[str, str]] = {
    "ejecutivo_oscuro": {
        "primary": "#0C4A6E",
        "accent": "#B45309",
        "text": "#0F172A",
        "muted": "#64748B",
        "surface": "#EFF5FA",
        "surface_alt": "#F7FAFD",
        "border": "#CBD5E1",
    },
    "minimalista_editorial": {
        "primary": "#1C1917",
        "accent": "#C2410C",
        "text": "#1C1917",
        "muted": "#78716C",
        "surface": "#F5F1EA",
        "surface_alt": "#FAF8F4",
        "border": "#DDD6CC",
    },
    "corporativo_azul": {
        "primary": "#1D4ED8",
        "accent": "#0369A1",
        "text": "#0F172A",
        "muted": "#64748B",
        "surface": "#EEF3FB",
        "surface_alt": "#F7FAFD",
        "border": "#D5DFED",
    },
    "financiero_verde": {
        "primary": "#166534",
        "accent": "#A16207",
        "text": "#0E2A1C",
        "muted": "#4B7A61",
        "surface": "#EAF4ED",
        "surface_alt": "#F6FBF7",
        "border": "#CBE1D2",
    },
    "informe_tecnico": {
        "primary": "#1E3A8A",
        "accent": "#0284C7",
        "text": "#0F172A",
        "muted": "#475569",
        "surface": "#F1F5F9",
        "surface_alt": "#F8FAFC",
        "border": "#CBD5E1",
    },
    "pitch_defensa": {
        "primary": "#0C4A6E",
        "accent": "#B45309",
        "text": "#0F172A",
        "muted": "#64748B",
        "surface": "#EFF5FA",
        "surface_alt": "#F7FAFD",
        "border": "#CBD5E1",
    },
    "academico_universidad": {
        "primary": "#1E3A5F",
        "accent": "#881337",
        "text": "#1C1917",
        "muted": "#57534E",
        "surface": "#F3F0E8",
        "surface_alt": "#FAF8F4",
        "border": "#D6D3D1",
    },
    "avance_sprint": {
        "primary": "#0F766E",
        "accent": "#B45309",
        "text": "#0F172A",
        "muted": "#475569",
        "surface": "#EFF6FF",
        "surface_alt": "#F8FAFC",
        "border": "#CBD5E1",
    },
    "ejecutivo_corporativo": {
        "primary": "#1D4ED8",
        "accent": "#0369A1",
        "text": "#0F172A",
        "muted": "#64748B",
        "surface": "#EEF3FB",
        "surface_alt": "#F7FAFD",
        "border": "#D5DFED",
    },
    "financiero_presupuesto": {
        "primary": "#166534",
        "accent": "#A16207",
        "text": "#0E2A1C",
        "muted": "#4B7A61",
        "surface": "#EAF4ED",
        "surface_alt": "#F6FBF7",
        "border": "#CBE1D2",
    },
    "editorial_caso": {
        "primary": "#1C1917",
        "accent": "#C2410C",
        "text": "#1C1917",
        "muted": "#78716C",
        "surface": "#F5F1EA",
        "surface_alt": "#FAF8F4",
        "border": "#DDD6CC",
    },
    "minimalista_blanco": {
        "primary": "#18181B",
        "accent": "#52525B",
        "text": "#18181B",
        "muted": "#71717A",
        "surface": "#F8FAFC",
        "surface_alt": "#F1F5F9",
        "border": "#E4E4E7",
    },
}


def get_style(name_or_key: str | None) -> EditorialStyle:
    """Busca un estilo editorial por nombre, clave o slug; si no existe, devuelve Informe Técnico."""
    if name_or_key:
        raw = str(name_or_key).strip()
        if raw.lower() in STYLES_BY_NAME:
            return STYLES_BY_NAME[raw.lower()]
        if raw in STYLES_BY_KEY:
            return STYLES_BY_KEY[raw]
        norm = _slug(raw)
        for s in EDITORIAL_STYLES:
            if _slug(s.name) == norm or _slug(s.key) == norm:
                return s
        for s in EDITORIAL_STYLES:
            if norm and (norm in _slug(s.name) or _slug(s.name) in norm):
                return s
    return STYLES_BY_KEY["informe_tecnico"]


def get_palette(name_or_key: str | None) -> Palette:
    """Busca una paleta por nombre, clave o slug; si no existe, devuelve Corporativo Azul."""
    if name_or_key:
        raw = str(name_or_key).strip()
        if raw.lower() in STYLES_BY_NAME:
            return STYLES_BY_NAME[raw.lower()].palette
        if raw in STYLES_BY_KEY:
            return STYLES_BY_KEY[raw].palette
        if raw.lower() in PALETTES_BY_NAME:
            return PALETTES_BY_NAME[raw.lower()]
        if raw in PALETTES_BY_KEY:
            return PALETTES_BY_KEY[raw]
        norm = _slug(raw)
        for s in EDITORIAL_STYLES:
            if _slug(s.name) == norm or _slug(s.key) == norm:
                return s.palette
        for p in PALETTES:
            if _slug(p.name) == norm or _slug(p.key) == norm:
                return p
        for s in EDITORIAL_STYLES:
            if norm and (norm in _slug(s.name) or _slug(s.name) in norm):
                return s.palette
        for p in PALETTES:
            if norm and (norm in _slug(p.name) or _slug(p.name) in norm):
                return p
    return PALETTES_BY_KEY["corporativo_azul"]


def _slug(text: str) -> str:
    text = unicodedata.normalize("NFKD", text or "")
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", "_", text.lower()).strip("_")


def print_palette(palette: Palette) -> Palette:
    """Variante para páginas blancas (DOCX y PDF informe)."""
    if palette.key in _PRINT_OVERRIDES:
        data = _PRINT_OVERRIDES[palette.key]
        return replace(
            palette,
            is_dark=False,
            bg="#FFFFFF",
            surface=data["surface"],
            surface_alt=data["surface_alt"],
            primary=data["primary"],
            accent=data["accent"],
            text=data["text"],
            muted=data["muted"],
            on_primary="#FFFFFF",
            border=data["border"],
            key=palette.key + "_print",
            name=palette.name,
        )
    # Paleta genérica (plantillas): garantizar contraste sobre blanco
    if palette.is_dark:
        primary = mix(palette.primary, "#000000", 0.55)
        accent = mix(palette.accent, "#000000", 0.3)
        surface = mix(palette.bg, "#FFFFFF", 0.92)
        surface_alt = mix(palette.bg, "#FFFFFF", 0.96)
        return replace(
            palette,
            is_dark=False,
            bg="#FFFFFF",
            surface=surface,
            surface_alt=surface_alt,
            primary=primary,
            accent=accent,
            text="#0F172A",
            muted="#64748B",
            on_primary="#FFFFFF",
            border="#CBD5E1",
            key=palette.key + "_print",
        )
    return replace(
        palette,
        is_dark=False,
        bg="#FFFFFF",
        on_primary=contrast_text(palette.primary),
        surface=palette.surface if is_light(palette.surface) else mix(palette.surface, "#FFFFFF", 0.85),
        surface_alt=palette.surface_alt if is_light(palette.surface_alt) else mix(palette.surface_alt, "#FFFFFF", 0.9),
        key=palette.key + "_print",
    )


def cover_palette(palette: Palette) -> Palette:
    """La portada usa la paleta original (con su propio fondo), aunque sea oscura."""
    return palette


# ---------------------------------------------------------------------------
# Paleta a partir de una plantilla .pptx / .docx
# ---------------------------------------------------------------------------

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _theme_color(node: ET.Element | None, fallback: str) -> str:
    if node is None:
        return fallback
    for child in node:
        tag = child.tag.split("}")[-1]
        if tag == "srgbClr":
            val = child.attrib.get("val")
            if val:
                return normalize_hex(val, fallback)
        if tag == "sysClr":
            val = child.attrib.get("lastClr") or child.attrib.get("val")
            if val:
                return normalize_hex(val, fallback)
    return fallback


def palette_from_office_template(path: str | Path) -> Palette | None:
    """Deriva una paleta de los colores y fuentes del tema de una plantilla Office."""
    try:
        p = Path(path)
        if not p.exists():
            return None
        with zipfile.ZipFile(p) as zf:
            names = zf.namelist()
            theme_name = None
            for prefix in ("ppt/theme/theme", "word/theme/theme"):
                candidates = sorted(n for n in names if n.startswith(prefix) and n.endswith(".xml"))
                if candidates:
                    theme_name = candidates[0]
                    break
            if not theme_name:
                return None
            root = ET.fromstring(zf.read(theme_name))
    except Exception:
        return None

    try:
        ns = {"a": _A_NS}
        scheme = root.find(".//a:clrScheme", ns)
        if scheme is None:
            return None
        colors: dict[str, str] = {}
        for tag in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink"):
            colors[tag] = _theme_color(scheme.find(f"a:{tag}", ns), "#000000" if tag.startswith("dk") else "#FFFFFF")

        bg = colors.get("lt1", "#FFFFFF")
        text = colors.get("dk1", "#111111")
        primary = colors.get("accent1", "#1D4ED8")
        accent = colors.get("accent2", "#F59E0B")

        title_font = "Segoe UI"
        body_font = "Segoe UI"
        major = root.find(".//a:fontScheme/a:majorFont/a:latin", ns)
        minor = root.find(".//a:fontScheme/a:minorFont/a:latin", ns)
        if major is not None and major.attrib.get("typeface"):
            title_font = major.attrib["typeface"]
        if minor is not None and minor.attrib.get("typeface"):
            body_font = minor.attrib["typeface"]

        dark = luminance(bg) < 0.45
        if dark:
            surface = mix(bg, "#FFFFFF", 0.08)
            surface_alt = mix(bg, "#FFFFFF", 0.15)
            muted = mix(text, bg, 0.35)
            border = mix(bg, "#FFFFFF", 0.24)
        else:
            surface = mix(bg, text, 0.06)
            surface_alt = mix(bg, text, 0.11)
            muted = mix(text, bg, 0.42)
            border = mix(bg, text, 0.18)
        if not is_light(bg) and not dark:
            dark = False
        # Asegurar contraste del texto principal
        if dark and luminance(text) < 0.55:
            text = "#F8FAFC"
        if (not dark) and luminance(text) > 0.5:
            text = "#111827"

        charts = tuple(
            c
            for c in (
                colors.get("accent1"),
                colors.get("accent2"),
                colors.get("accent3"),
                colors.get("accent4"),
                colors.get("accent5"),
                colors.get("accent6"),
            )
            if c and luminance(c) > 0.08 and luminance(c) < 0.92
        ) or ("#1D4ED8", "#0EA5E9", "#6366F1", "#14B8A6", "#F59E0B", "#EF4444")
        if len(charts) < 4:
            charts = charts + tuple(get_palette("corporativo_azul").chart_colors[len(charts):])

        return Palette(
            key="plantilla",
            name=f"Plantilla · {p.stem}"[:42],
            description="Colores y tipografías tomados de tu plantilla.",
            is_dark=dark,
            bg=bg,
            surface=surface,
            surface_alt=surface_alt,
            primary=primary,
            accent=accent,
            text=text,
            muted=muted,
            on_primary=contrast_text(primary),
            border=border,
            chart_colors=charts,
            title_font=title_font or "Segoe UI",
            body_font=body_font or "Segoe UI",
        )
    except Exception:
        return None


def resolve_document_palette(doc) -> tuple[Palette, bool]:
    """Devuelve (paleta, derivada_de_plantilla) para un DocumentModel."""
    template = getattr(doc, "template_path", "") or ""
    kind = getattr(doc, "template_kind", "") or ""
    if template and (kind == "pptx" or template.lower().endswith(".pptx")):
        derived = palette_from_office_template(template)
        if derived is not None:
            return derived, True
    return get_palette(getattr(doc, "palette", "")), False
