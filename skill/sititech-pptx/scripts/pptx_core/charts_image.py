"""Brand-styled chart images (combo, heatmap, gantt) via the matplotlib OO API (spec §11.3)."""

from __future__ import annotations

import matplotlib

matplotlib.use("Agg")

import datetime as dt
import functools
import io
import threading
from dataclasses import dataclass
from typing import Any

import matplotlib.dates as mdates
from matplotlib import font_manager, rc_context
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.colors import LinearSegmentedColormap, to_rgb
from matplotlib.figure import Figure

from .models import ComboChart, GanttChart, HeatmapChart

DPI = 200
EMU_PER_INCH = 914400
FALLBACK_FONT = "DejaVu Sans"
DEFAULT_INK = "#404040"
TICK_PT, LABEL_PT, TITLE_PT, ANNOT_PT = 14, 14, 16, 13
# matplotlib's rcParams are process-global; font selection is serialized with this lock.
_RC_LOCK = threading.Lock()


@dataclass(frozen=True)
class Ink:
    """Text and grid colors derived from the template's text color."""

    text: str
    grid: tuple[float, float, float, float]

    @classmethod
    def from_hex(cls, color: str | None) -> Ink:
        c = color or DEFAULT_INK
        r, g, b = to_rgb(c)
        return cls(c, (r, g, b, 0.25))


@functools.lru_cache(maxsize=32)
def resolve_font(name: str | None) -> str:
    """Return ``name`` if matplotlib can find it, else DejaVu Sans."""
    if not name:
        return FALLBACK_FONT
    try:
        font_manager.findfont(font_manager.FontProperties(family=name), fallback_to_default=False)
        return name
    except (ValueError, RuntimeError):
        return FALLBACK_FONT


def _style_axes(ax: Any, ink: Ink, grid_axis: str = "y") -> None:
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_color(ink.grid)
    ax.tick_params(colors=ink.text, labelsize=TICK_PT, length=0)
    if grid_axis:
        ax.grid(axis=grid_axis, color=ink.grid, linewidth=0.8)
        ax.set_axisbelow(True)


def _legend(ax: Any, ink: Ink, handles: list, labels: list) -> None:
    """Legend at the top left, above the plot area, without frame."""
    if not handles:
        return
    leg = ax.legend(
        handles,
        labels,
        loc="lower left",
        bbox_to_anchor=(0, 1.01),
        ncol=min(len(labels), 6),
        frameon=False,
        fontsize=LABEL_PT,
        borderaxespad=0,
        handlelength=1.2,
        columnspacing=1.2,
    )
    for t in leg.get_texts():
        t.set_color(ink.text)


def _titles(ax: Any, chart: Any, ink: Ink) -> None:
    if chart.title:
        ax.set_title(chart.title, color=ink.text, fontsize=TITLE_PT, loc="left", pad=28)
    if chart.y_title:
        ax.set_ylabel(chart.y_title, color=ink.text, fontsize=LABEL_PT)
    if chart.x_title:
        ax.set_xlabel(chart.x_title, color=ink.text, fontsize=LABEL_PT)


def _combo(fig: Figure, chart: ComboChart, palette: list[str], ink: Ink) -> None:
    ax = fig.add_subplot(111)
    _style_axes(ax, ink)
    n = len(chart.categories)
    nb = max(1, len(chart.bars))
    width = 0.8 / nb
    xs = list(range(n))
    for i, (name, vals) in enumerate(chart.bars.items()):
        offs = [x - 0.4 + width * (i + 0.5) for x in xs]
        ax.bar(offs, vals, width=width * 0.95, color=palette[i % len(palette)], label=name)
    bar_max = max((abs(v) for vals in chart.bars.values() for v in vals), default=0) or 1
    line_max = max((abs(v) for vals in chart.lines.values() for v in vals), default=0) or 1
    secondary = max(bar_max, line_max) / min(bar_max, line_max) > 5
    lax = ax.twinx() if secondary else ax
    if secondary:
        _style_axes(lax, ink, grid_axis="")
        lax.spines["right"].set_visible(True)
        lax.spines["right"].set_color(ink.grid)
        lax.spines["left"].set_visible(False)
    offset = len(chart.bars)
    for j, (name, vals) in enumerate(chart.lines.items()):
        color = palette[(offset + j) % len(palette)]
        lax.plot(xs, vals, color=color, marker="o", linewidth=2.5, markersize=6, label=name)
    ax.set_xticks(xs, chart.categories)
    _titles(ax, chart, ink)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = lax.get_legend_handles_labels() if secondary else ([], [])
    _legend(ax, ink, h1 + h2, l1 + l2)


def _heatmap(fig: Figure, chart: HeatmapChart, palette: list[str], ink: Ink) -> None:
    ax = fig.add_subplot(111)
    cmap = LinearSegmentedColormap.from_list("brand", ["#FFFFFF", palette[0]])
    im = ax.imshow(chart.values, cmap=cmap, aspect="auto")
    ax.set_xticks(range(len(chart.x)), chart.x)
    ax.set_yticks(range(len(chart.y)), chart.y)
    ax.tick_params(colors=ink.text, labelsize=TICK_PT, length=0)
    for side in ax.spines.values():
        side.set_visible(False)
    flat = [v for row in chart.values for v in row]
    if len(flat) <= 60:
        lo, hi = min(flat), max(flat)
        span = (hi - lo) or 1
        dark = to_rgb(palette[0])
        dark_lum = 0.299 * dark[0] + 0.587 * dark[1] + 0.114 * dark[2]
        for yi, row in enumerate(chart.values):
            for xi, v in enumerate(row):
                lum = 1 - (v - lo) / span * (1 - dark_lum)
                color = "white" if lum < 0.55 else "#262626"
                ax.text(xi, yi, _fmt(v, chart.number_format), ha="center", va="center", fontsize=ANNOT_PT, color=color)
    cb = fig.colorbar(im, ax=ax, fraction=0.04, pad=0.02)
    cb.outline.set_visible(False)
    cb.ax.tick_params(labelsize=TICK_PT - 1, colors=ink.text, length=0)
    _titles(ax, chart, ink)


def _fmt(v: float, fmt: str | None) -> str:
    if fmt and fmt.endswith("%"):
        decimals = len(fmt.split(".")[1]) - 1 if "." in fmt else 0
        return f"{v * 100:.{max(decimals, 0)}f}%"
    if fmt and "." in fmt:
        return f"{v:,.{len(fmt.split('.')[1])}f}"
    return f"{v:,.0f}" if float(v).is_integer() else f"{v:,.1f}"


def _gantt(fig: Figure, chart: GanttChart, palette: list[str], ink: Ink, today: dt.date | None = None) -> None:
    ax = fig.add_subplot(111)
    _style_axes(ax, ink, grid_axis="x")
    groups: dict[str, str] = {}
    for t in chart.tasks:
        g = t.group or ""
        if g not in groups:
            groups[g] = palette[len(groups) % len(palette)]
    starts = [dt.date.fromisoformat(t.start) for t in chart.tasks]
    ends = [dt.date.fromisoformat(t.end) for t in chart.tasks]
    for i, t in enumerate(chart.tasks):
        s = mdates.date2num(starts[i])
        width = mdates.date2num(ends[i]) - s + 1
        ax.barh(i, width, left=s, height=0.6, color=groups[t.group or ""], label=t.group or None)
    ax.set_yticks(range(len(chart.tasks)), [t.name for t in chart.tasks])
    ax.invert_yaxis()
    lo, hi = min(starts), max(ends)
    ax.set_xlim(mdates.date2num(lo) - 1, mdates.date2num(hi) + 2)
    span_days = (hi - lo).days
    interval = 1 if span_days <= 400 else 3 if span_days <= 1200 else 6
    ax.xaxis.set_major_locator(mdates.MonthLocator(interval=interval))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b %Y"))
    today = today or dt.date.today()
    if lo <= today <= hi:
        ax.axvline(mdates.date2num(today), color=palette[3 % len(palette)], linewidth=1.5, linestyle="--")
    _titles(ax, chart, ink)
    if any(groups):
        handles, labels = ax.get_legend_handles_labels()
        seen: dict[str, Any] = {}
        for h, lab in zip(handles, labels, strict=False):
            seen.setdefault(lab, h)
        _legend(ax, ink, list(seen.values()), list(seen))


def render_chart(
    chart: Any,
    width_emu: int,
    height_emu: int,
    palette: list[str],
    font: str | None,
    today: dt.date | None = None,
    text_color: str | None = None,
) -> bytes:
    """Render a combo/heatmap/gantt chart as transparent PNG sized to the placeholder aspect ratio."""
    w_in = max(width_emu / EMU_PER_INCH, 1.0)
    h_in = max(height_emu / EMU_PER_INCH, 0.6)
    family = resolve_font(font)
    ink = Ink.from_hex(text_color)
    with _RC_LOCK, rc_context({"font.family": [family, FALLBACK_FONT], "axes.unicode_minus": False}):
        fig = Figure(figsize=(w_in, h_in), dpi=DPI)
        fig.patch.set_alpha(0)
        FigureCanvasAgg(fig)
        if isinstance(chart, ComboChart):
            _combo(fig, chart, palette, ink)
        elif isinstance(chart, HeatmapChart):
            _heatmap(fig, chart, palette, ink)
        elif isinstance(chart, GanttChart):
            _gantt(fig, chart, palette, ink, today)
        else:
            raise ValueError(f"not an image chart type: {chart.type}")
        for ax in fig.axes:
            ax.patch.set_alpha(0)
        fig.tight_layout(pad=0.4)
        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=DPI, transparent=True)
    return buf.getvalue()
