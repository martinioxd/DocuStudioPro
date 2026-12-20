"""Gráficos: resolución de datos de hoja y render PNG con matplotlib.

- `resolve_sheet_chart(sheet)` convierte las referencias a columnas de una hoja
  en categorías y series numéricas listas para pintar.
- `render_chart_png(chart, palette, out_path)` genera una imagen PNG (fondo
  blanco) que usan Word, el PDF informe y la vista previa de la interfaz.
- PowerPoint y Excel usan gráficos nativos editables (no pasan por aquí).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from core.formula_eval import cell_display, evaluate_sheet
from core.models import ChartSpec, SheetModel
from core.palettes import Palette, hex_to_rgb

_TEXT_DARK = "#111827"
_TEXT_SOFT = "#4B5563"
_GRID = "#E5E7EB"
_AXIS = "#D1D5DB"


def resolve_sheet_chart(sheet: SheetModel) -> ChartSpec | None:
    """Devuelve un ChartSpec con datos literales a partir del gráfico de una hoja."""
    chart = sheet.chart
    if chart is None or not sheet.headers:
        return None
    cat_col = chart.category_col if chart.category_col is not None and 0 <= chart.category_col < len(sheet.headers) else 0
    series_cols = [c for c in chart.series_cols if 0 <= c < len(sheet.headers) and c != cat_col]
    if not series_cols:
        return None
    try:
        computed = evaluate_sheet(sheet)
    except Exception:
        return None
    total = set(sheet.total_rows)
    data_rows = [
        r
        for r in range(len(sheet.rows))
        if r not in total and any(str(c).strip() for c in sheet.rows[r])
    ]
    if not data_rows:
        return None
    categories: list[str] = []
    for r in data_rows:
        fmt = sheet.column_formats.get(sheet.headers[cat_col], "text")
        value = computed[r][cat_col] if cat_col < len(computed[r]) else None
        label = cell_display(value, fmt)
        if not label:
            label = str(sheet.rows[r][cat_col]).strip()
        categories.append(label or f"Fila {r + 2}")
    series: list[dict[str, Any]] = []
    for c in series_cols:
        values: list[float] = []
        for r in data_rows:
            value = computed[r][c] if c < len(computed[r]) else None
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                values.append(float(value))
            else:
                values.append(0.0)
        series.append({"name": sheet.headers[c], "values": values})
    if not series or not categories:
        return None
    return ChartSpec(
        chart_type=chart.chart_type,
        title=chart.title or f"{sheet.headers[series_cols[0]]} por {sheet.headers[cat_col]}",
        categories=categories,
        series=series,
        stacked=chart.stacked,
    ).normalized()


def _short_number(value: float) -> str:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return str(value)
    absolute = abs(number)
    if absolute >= 1_000_000:
        text = f"{number / 1_000_000:.1f}M"
    elif absolute >= 1_000:
        text = f"{number / 1_000:.1f}k"
    elif absolute >= 100 or number.is_integer():
        text = f"{number:.0f}"
    else:
        text = f"{number:.2f}".rstrip("0").rstrip(".")
    return text.replace(".", ",")


def _rgb(color: str) -> tuple[float, float, float]:
    r, g, b = hex_to_rgb(color)
    return r / 255.0, g / 255.0, b / 255.0


def render_chart_png(
    chart: ChartSpec,
    palette: Palette,
    out_path: str | Path,
    width: float = 9.0,
    height: float = 5.0,
    dpi: int = 150,
) -> str | None:
    """Renderiza un gráfico a PNG con fondo blanco. Devuelve la ruta o None."""
    chart = chart.normalized()
    series = [s for s in chart.series if s.get("values")]
    if not series or not chart.categories:
        return None
    try:
        from matplotlib.backends.backend_agg import FigureCanvasAgg
        from matplotlib.figure import Figure
        from matplotlib.ticker import FuncFormatter
    except Exception:
        return None

    colors = list(palette.chart_colors) or ["#1D4ED8", "#0EA5E9", "#F59E0B", "#14B8A6"]
    fig = Figure(figsize=(width, height), dpi=dpi, facecolor="#FFFFFF")
    FigureCanvasAgg(fig)
    ax = fig.add_subplot(111)
    ax.set_facecolor("#FFFFFF")

    chart_type = chart.chart_type
    cats = chart.categories
    n = len(cats)
    x = list(range(n))
    title = chart.title or ""
    show_legend = False

    try:
        if chart_type in ("pie", "doughnut"):
            values = [max(0.0, float(v)) for v in series[0]["values"][:n]]
            if sum(values) <= 0:
                return None
            wedge_colors = [colors[i % len(colors)] for i in range(len(values))]
            if chart_type == "doughnut":
                wedges, texts, autotexts = ax.pie(
                    values,
                    labels=cats,
                    colors=wedge_colors,
                    autopct="%1.0f%%",
                    startangle=90,
                    pctdistance=0.78,
                    wedgeprops={"width": 0.42, "edgecolor": "#FFFFFF", "linewidth": 1.5},
                    textprops={"color": _TEXT_DARK, "fontsize": 9.5},
                )
            else:
                wedges, texts, autotexts = ax.pie(
                    values,
                    labels=cats,
                    colors=wedge_colors,
                    autopct="%1.0f%%",
                    startangle=90,
                    wedgeprops={"edgecolor": "#FFFFFF", "linewidth": 1.5},
                    textprops={"color": _TEXT_DARK, "fontsize": 9.5},
                )
            for autotext in autotexts:
                autotext.set_color("#FFFFFF")
                autotext.set_fontsize(8.5)
                autotext.set_fontweight("bold")
            ax.axis("equal")
        elif chart_type == "line":
            for i, s in enumerate(series):
                values = [float(v) for v in s["values"][:n]]
                color = _rgb(colors[i % len(colors)])
                ax.plot(
                    x,
                    values,
                    marker="o",
                    markersize=5,
                    linewidth=2.4,
                    color=color,
                    label=str(s.get("name", f"Serie {i + 1}")),
                )
            show_legend = True
            ax.grid(axis="y", color=_GRID, linewidth=0.9)
            ax.set_axisbelow(True)
        else:  # bar
            count = len(series)
            group_width = 0.78
            bar_width = group_width / count
            for i, s in enumerate(series):
                values = [float(v) for v in s["values"][:n]]
                offsets = [xi - group_width / 2 + bar_width * (i + 0.5) for xi in x]
                bottom = [0.0] * n
                if chart.stacked and i > 0:
                    for j in range(n):
                        bottom[j] = sum(float(prev["values"][j]) for prev in series[:i])
                bars = ax.bar(
                    offsets,
                    values,
                    width=bar_width,
                    bottom=bottom if chart.stacked else None,
                    color=_rgb(colors[i % len(colors)]),
                    label=str(s.get("name", f"Serie {i + 1}")),
                    edgecolor="none",
                    zorder=3,
                )
                if count * n <= 16:
                    for bar, val, base in zip(bars, values, bottom):
                        ax.annotate(
                            _short_number(val),
                            xy=(bar.get_x() + bar.get_width() / 2, base + (val if val >= 0 else 0)),
                            xytext=(0, 3),
                            textcoords="offset points",
                            ha="center",
                            va="bottom",
                            fontsize=8,
                            color=_TEXT_SOFT,
                        )
            show_legend = count > 1
            ax.grid(axis="y", color=_GRID, linewidth=0.9)
            ax.set_axisbelow(True)

        if chart_type not in ("pie", "doughnut"):
            ax.set_xticks(x)
            labels = [str(c) for c in cats]
            rotation = 0 if n <= 6 and max((len(lbl) for lbl in labels), default=0) <= 10 else 28
            ax.set_xticklabels(labels, rotation=rotation, ha="right" if rotation else "center", fontsize=9.5, color=_TEXT_SOFT)
            ax.tick_params(axis="y", labelsize=9.5, colors=_TEXT_SOFT)
            ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _pos: _short_number(v)))
            ax.tick_params(axis="both", length=0)
            for side in ("top", "right", "left"):
                ax.spines[side].set_visible(False)
            ax.spines["bottom"].set_color(_AXIS)
            if show_legend:
                ax.legend(
                    frameon=False,
                    loc="upper right",
                    fontsize=9.5,
                    labelcolor=_TEXT_DARK,
                    ncols=min(len(series), 4),
                )

        if title:
            ax.set_title(title, fontsize=13, fontweight="bold", color=_TEXT_DARK, loc="left", pad=14)
        fig.tight_layout(pad=1.1)
        out = Path(out_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        fig.savefig(out, facecolor="#FFFFFF", edgecolor="none")
        return str(out)
    except Exception:
        return None
    finally:
        try:
            fig.clear()
        except Exception:
            pass
