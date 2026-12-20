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
}


def get_palette(name_or_key: str | None) -> Palette:
    """Busca una paleta por nombre, clave o slug; si no existe, devuelve Corporativo Azul."""
    if name_or_key:
        raw = str(name_or_key).strip()
        if raw.lower() in PALETTES_BY_NAME:
            return PALETTES_BY_NAME[raw.lower()]
        if raw in PALETTES_BY_KEY:
            return PALETTES_BY_KEY[raw]
        norm = _slug(raw)
        for p in PALETTES:
            if _slug(p.name) == norm or _slug(p.key) == norm:
                return p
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
