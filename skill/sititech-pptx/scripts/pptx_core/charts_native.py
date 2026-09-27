"""Native, editable PowerPoint charts via the python-pptx chart API (spec §11.1-11.2)."""

from __future__ import annotations

from typing import Any

from lxml import etree
from pptx.chart.data import BubbleChartData, CategoryChartData, XyChartData
from pptx.chart.datalabel import DataLabels
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.util import Pt

from .models import BubbleChart, CategoryChart, ScatterChart, WaterfallChart

XL_TYPES = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "stacked": XL_CHART_TYPE.COLUMN_STACKED,
    "stacked100": XL_CHART_TYPE.COLUMN_STACKED_100,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "area": XL_CHART_TYPE.AREA,
    "pie": XL_CHART_TYPE.PIE,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
    "scatter": XL_CHART_TYPE.XY_SCATTER,
    "bubble": XL_CHART_TYPE.BUBBLE,
    "waterfall": XL_CHART_TYPE.COLUMN_STACKED,
}
NO_AXES = ("pie", "doughnut")
ZERO_BASED = ("column", "bar", "stacked", "area")
CHART_FONT_PT = 12
GRIDLINE = "#E5E7EB"
WF_UP = "#3A9D5D"
WF_DOWN = "#D64545"


def _luminance(hex_color: str) -> float:
    h = hex_color.lstrip("#")
    r, g, b = (int(h[i : i + 2], 16) / 255 for i in (0, 2, 4))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _all_non_negative(spec: Any) -> bool:
    return all(v >= 0 for vals in getattr(spec, "series", {}).values() for v in vals)


WATERFALL_NAMES = {
    "base": "Base",
    "up": "Increase",
    "down": "Decrease",
    "total": "Total",
    "up_x": "Increase ",
    "down_x": "Decrease ",
}
HIDDEN_WATERFALL = ("base", "up_x", "down_x")


def waterfall_series(values: list[float], totals: list[int]) -> dict[str, list[float | None]]:
    """Stacked-column series for a waterfall. Deltas are relative; ``totals`` indexes are absolute bars.

    Positive and negative values stack independently from zero, so a delta that crosses zero is split
    into a positive part (``up``/``down``) and a negative part (``up_x``/``down_x``).
    """
    n = len(values)
    s: dict[str, list[float | None]] = {k: [None] * n for k in WATERFALL_NAMES}
    total_set = set(totals)
    running = 0.0
    for i, v in enumerate(values):
        if i in total_set:
            s["total"][i] = v
            running = v
            continue
        start, end = running, running + v
        running = end
        lo, hi = min(start, end), max(start, end)
        key = "up" if v >= 0 else "down"
        if lo >= 0:
            s["base"][i], s[key][i] = lo, hi - lo
        elif hi <= 0:
            s["base"][i], s[key][i] = hi, lo - hi
        else:
            s["base"][i], s[key][i], s[f"{key}_x"][i] = 0.0, hi, lo
    return {k: v for k, v in s.items() if k == "base" or any(x not in (None, 0) for x in v)}


def build_chart_data(chart: Any) -> tuple[Any, Any]:
    """(XL_CHART_TYPE, chart data) for a native chart model."""
    fmt = chart.number_format
    kw = {"number_format": fmt} if fmt else {}
    if isinstance(chart, CategoryChart):
        data = CategoryChartData(**kw)
        data.categories = chart.categories
        for name, vals in chart.series.items():
            data.add_series(name, vals)
    elif isinstance(chart, ScatterChart):
        data = XyChartData(**kw)
        for name, pts in chart.series.items():
            ser = data.add_series(name)
            for x, y in pts:
                ser.add_data_point(x, y)
    elif isinstance(chart, BubbleChart):
        data = BubbleChartData(**kw)
        for name, pts in chart.series.items():
            ser = data.add_series(name)
            for x, y, size in pts:
                ser.add_data_point(x, y, size)
    elif isinstance(chart, WaterfallChart):
        data = CategoryChartData(**kw)
        data.categories = chart.categories
        for key, vals in waterfall_series(chart.values, chart.totals).items():
            data.add_series(WATERFALL_NAMES[key], vals)
    else:
        raise ValueError(f"not a native chart type: {chart.type}")
    return XL_TYPES[chart.type], data


def _rgb(hex_color: str) -> RGBColor:
    return RGBColor.from_string(hex_color.lstrip("#").upper())


def _hide_legend_entries(chart: Any, indexes: list[int]) -> None:
    legend = chart._chartSpace.chart.find(qn("c:legend"))
    if legend is None:
        return
    pos = legend.find(qn("c:legendPos"))
    insert_at = list(legend).index(pos) + 1 if pos is not None else 0
    for offset, idx in enumerate(indexes):
        entry = etree.Element(qn("c:legendEntry"))
        etree.SubElement(entry, qn("c:idx"), val=str(idx))
        etree.SubElement(entry, qn("c:delete"), val="1")
        legend.insert(insert_at + offset, entry)


def _set_axis_title(axis: Any, text: str | None) -> None:
    if text:
        axis.has_title = True
        axis.axis_title.text_frame.text = text


def _style(chart_obj: Any, spec: Any, palette: list[str]) -> None:
    ctype = spec.type
    if spec.title:
        chart_obj.has_title = True
        chart_obj.chart_title.text_frame.text = spec.title
    else:
        chart_obj.has_title = False

    plot = chart_obj.plots[0]
    if ctype not in (*NO_AXES, "bubble"):
        plot.vary_by_categories = False
    for ser in plot.series:
        if hasattr(ser, "invert_if_negative"):
            ser.invert_if_negative = False
    visible = len(plot.series)
    hidden: list[int] = []
    if ctype == "waterfall":
        plot.gap_width = 50
        plot.overlap = 100
        darkest = min(palette[:4], key=_luminance)
        colors = {"Increase": WF_UP, "Decrease": WF_DOWN, "Total": darkest}
        for i, ser in enumerate(plot.series):
            name = ser.name
            if name in (WATERFALL_NAMES[k] for k in HIDDEN_WATERFALL):
                hidden.append(i)
            if name == WATERFALL_NAMES["base"]:
                ser.format.fill.background()
                ser.format.line.fill.background()
                continue
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = _rgb(colors[name.strip()])
        visible = len(plot.series) - len(hidden)

    show_legend = spec.legend if spec.legend is not None else (visible > 1 or ctype in NO_AXES)
    chart_obj.has_legend = bool(show_legend)
    if show_legend:
        chart_obj.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart_obj.legend.include_in_layout = False
        if hidden:
            _hide_legend_entries(chart_obj, hidden)

    if spec.data_labels and ctype == "waterfall":
        _waterfall_labels(plot, spec)
    elif spec.data_labels:
        if ctype in ("scatter", "bubble"):
            dls = [DataLabels(s._element.get_or_add_dLbls()) for s in plot.series]
        else:
            plot.has_data_labels = True
            dls = [plot.data_labels]
        for dl in dls:
            dl.show_value = True
            if spec.number_format:
                dl.number_format = spec.number_format
                dl.number_format_is_linked = False

    chart_obj.font.size = Pt(CHART_FONT_PT)
    if ctype not in NO_AXES:
        value_axis = chart_obj.value_axis
        if ctype in ZERO_BASED and _all_non_negative(spec):
            value_axis.minimum_scale = 0  # bars/areas must start at zero, or differences look exaggerated
        if spec.number_format:
            value_axis.tick_labels.number_format = spec.number_format
            value_axis.tick_labels.number_format_is_linked = False
        _set_axis_title(value_axis, spec.y_title)
        _set_axis_title(chart_obj.category_axis, spec.x_title)
        # executive declutter: light gridlines, no value-axis line; labelled bars need no value axis at all
        value_axis.format.line.fill.background()
        if value_axis.has_major_gridlines:
            gl = value_axis.major_gridlines.format.line
            gl.color.rgb = _rgb(GRIDLINE)
            gl.width = Pt(0.75)
        if spec.data_labels and ctype in ("column", "bar", "stacked", "waterfall") and not spec.y_title:
            value_axis.has_major_gridlines = False
            value_axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
        if ctype == "bar":
            chart_obj.category_axis.reverse_order = True  # first category on top, like a ranking
            value_axis.tick_label_position = (
                XL_TICK_LABEL_POSITION.NONE if spec.data_labels else XL_TICK_LABEL_POSITION.HIGH
            )


def format_value(v: float, fmt: str | None, signed: bool = False) -> str:
    """Format a number for a custom data label using a small subset of Excel formats."""
    pct = bool(fmt) and fmt.endswith("%")
    x = v * 100 if pct else v
    core = (fmt or "").rstrip("%")
    decimals = len(core.split(".")[1]) if "." in core else (0 if fmt else (0 if float(x).is_integer() else 1))
    thousands = "," in core or not fmt
    text = f"{abs(x):,.{decimals}f}" if thousands else f"{abs(x):.{decimals}f}"
    sign = "-" if x < 0 else ("+" if signed and x > 0 else "")
    return f"{sign}{text}{'%' if pct else ''}"


def _waterfall_labels(plot: Any, spec: WaterfallChart) -> None:
    """One label per bar with the real value: signed delta for steps, absolute value for totals."""
    series = {s.name: s for s in plot.series}
    totals = set(spec.totals)
    for i, v in enumerate(spec.values):
        if i in totals:
            target = series.get(WATERFALL_NAMES["total"])
            text = format_value(v, spec.number_format)
        else:
            target = series.get(WATERFALL_NAMES["up" if v >= 0 else "down"])
            text = format_value(v, spec.number_format, signed=True)
        if target is None:
            continue
        values = list(target.values)
        if i >= len(values) or values[i] is None:
            continue
        tf = target.points[i].data_label.text_frame
        tf.text = text
        for run in tf.paragraphs[0].runs:
            run.font.bold = True
            run.font.color.rgb = _rgb("#FFFFFF")


def add_chart(slide: Any, ph: Any, spec: Any, palette: list[str], bounds: tuple[int, int, int, int]) -> Any:
    """Insert a native chart into ``ph`` (chart placeholder) or at ``bounds`` (removing ``ph``)."""
    xl_type, data = build_chart_data(spec)
    left, top, width, height = bounds
    if ph is not None and ph.placeholder_format.type == PP_PLACEHOLDER.CHART:
        frame = ph.insert_chart(xl_type, data)
        frame.left, frame.top, frame.width, frame.height = left, top, width, height
    else:
        frame = slide.shapes.add_chart(xl_type, left, top, width, height, data)
        if ph is not None:
            ph._element.getparent().remove(ph._element)
    _style(frame.chart, spec, palette)
    return frame
