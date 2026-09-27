from __future__ import annotations

import pytest
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml.ns import qn
from pptx_core.charts_native import build_chart_data, waterfall_series
from pptx_core.models import ChartAdapter

from tests.helpers import build

CATS = ["Q1", "Q2", "Q3"]
CHARTS = {
    "column": (
        {"categories": CATS, "series": {"A": [1, 2, 3], "B": [2, 3, 4]}},
        XL_CHART_TYPE.COLUMN_CLUSTERED,
    ),
    "bar": ({"categories": CATS, "series": {"A": [1, 2, 3]}}, XL_CHART_TYPE.BAR_CLUSTERED),
    "stacked": (
        {"categories": CATS, "series": {"A": [1, 2, 3], "B": [1, 1, 1]}},
        XL_CHART_TYPE.COLUMN_STACKED,
    ),
    "stacked100": (
        {"categories": CATS, "series": {"A": [1, 2, 3], "B": [1, 1, 1]}},
        XL_CHART_TYPE.COLUMN_STACKED_100,
    ),
    "line": ({"categories": CATS, "series": {"A": [1, 2, 3]}}, XL_CHART_TYPE.LINE_MARKERS),
    "area": ({"categories": CATS, "series": {"A": [1, 2, 3]}}, XL_CHART_TYPE.AREA),
    "pie": ({"categories": CATS, "series": {"A": [1, 2, 3]}}, XL_CHART_TYPE.PIE),
    "doughnut": ({"categories": CATS, "series": {"A": [1, 2, 3]}}, XL_CHART_TYPE.DOUGHNUT),
    "scatter": ({"series": {"A": [[1, 2], [2, 3.5]]}}, XL_CHART_TYPE.XY_SCATTER),
    "bubble": ({"series": {"A": [[1, 2, 5], [2, 3, 10]]}}, XL_CHART_TYPE.BUBBLE),
    "waterfall": (
        {"categories": ["Start", "Up", "Down", "End"], "values": [10, 5, -3, 12], "totals": [0, 3]},
        None,
    ),
}


def _slide(chart: dict) -> dict:
    return {"layout": "title_and_content", "content": {"title": "Chart", "content": chart}}


def _charts(prs):
    return [s for slide in prs.slides for s in slide.shapes if s.has_chart]


def test_at05_all_native_types_render_editable(library, entry):
    plan = {
        "title": "Native",
        "slides": [
            _slide({"type": t, "data_labels": True, "number_format": "0.0", **d}) for t, (d, _) in CHARTS.items()
        ],
    }
    prs, stats, _ = build(plan, library)
    assert stats.charts_native == 11
    frames = _charts(prs)
    assert len(frames) == 11
    bounds = entry.bounds[1][1]
    for frame, (ctype, (_, xl)) in zip(frames, CHARTS.items(), strict=True):
        chart = frame.chart
        if xl is not None:
            assert chart.chart_type == xl, ctype
        # editable: embedded workbook present
        wb = chart.part.chart_workbook.xlsx_part
        assert wb is not None and len(wb.blob) > 0, ctype
        # exact placeholder bounds (FR-08)
        assert (frame.left, frame.top, frame.width, frame.height) == bounds
        assert chart.has_title is False
    pie = frames[6].chart
    assert pie.has_legend
    assert frames[1].chart.has_legend is False  # single-series bar
    assert frames[0].chart.has_legend is True
    col = frames[0].chart
    assert col.plots[0].data_labels.number_format == "0.0"
    assert col.value_axis.tick_labels.number_format == "0.0"


def test_at06_waterfall(library, entry):
    plan = {
        "title": "WF",
        "slides": [_slide({"type": "waterfall", "legend": True, **CHARTS["waterfall"][0]})],
    }
    prs, *_ = build(plan, library)
    chart = _charts(prs)[0].chart
    assert chart.chart_type == XL_CHART_TYPE.COLUMN_STACKED
    series = {s.name: list(s.values) for s in chart.plots[0].series}
    assert series["Base"] == [None, 10.0, 12.0, None]
    assert series["Increase"] == [None, 5.0, None, None]
    assert series["Decrease"] == [None, None, 3.0, None]
    assert series["Total"] == [10.0, None, None, 12.0]
    base = chart.plots[0].series[0]
    assert base._element.spPr.find(qn("a:noFill")) is not None
    # base hidden from legend
    legend = chart._chartSpace.chart.find(qn("c:legend"))
    deleted = [e.find(qn("c:idx")).get("val") for e in legend.findall(qn("c:legendEntry"))]
    assert deleted == ["0"]
    colors = {s.name: str(s.format.fill.fore_color.rgb) for s in list(chart.plots[0].series)[1:]}
    assert colors["Increase"] == "3A9D5D"
    assert colors["Decrease"] == "D64545"
    darkest = min(entry.palette[:4], key=lambda c: sum(int(c.lstrip("#")[i : i + 2], 16) for i in (0, 2, 4)))
    assert colors["Total"] == darkest.lstrip("#")


def test_waterfall_series_math():
    s = waterfall_series([100, 20, -10, 110], [0, 3])
    assert s["total"] == [100, None, None, 110]
    assert s["base"] == [None, 100, 110, None]
    assert s["up"][1] == 20 and s["down"][2] == 10
    assert "up_x" not in s and "down_x" not in s
    # crossing zero and negative region
    s = waterfall_series([5, -8, -2, 6], [])
    assert s["base"] == [0, 0, -3, 0]
    assert s["up"][0] == 5
    assert s["down"][1] == 5 and s["down_x"][1] == -3
    assert s["down"][2] == -2
    assert s["up"][3] == 1 and s["up_x"][3] == -5


def test_waterfall_labels_show_real_deltas(library):
    spec = {
        "type": "waterfall",
        "categories": list("abcde"),
        "values": [100, 12, -5, -150, 0],
        "totals": [0],
        "data_labels": True,
    }
    prs, *_ = build({"title": "WF", "slides": [_slide(spec)]}, library)
    plot = _charts(prs)[0].chart.plots[0]
    labels = {}
    for ser in plot.series:
        for i, v in enumerate(ser.values):
            if v is None:
                continue
            dl = ser.points[i].data_label
            if dl.has_text_frame:
                labels[i] = (ser.name, dl.text_frame.text)
    assert labels[0] == ("Total", "100")
    assert labels[1] == ("Increase", "+12")
    assert labels[2] == ("Decrease", "-5")
    assert labels[3][1] == "-150"  # crosses zero: one label with the full delta
    assert not any(name.endswith(" ") for name, _ in labels.values())  # none on hidden split series


def test_bar_charts_start_at_zero(library):
    spec = {"type": "column", "categories": CATS, "series": {"Revenue": [4.1, 4.4, 4.9]}}
    line = {"type": "line", "categories": CATS, "series": {"NPS": [31, 35, 42]}}
    neg = {"type": "column", "categories": CATS, "series": {"Delta": [-1, 2, 3]}}
    prs, *_ = build({"title": "t", "slides": [_slide(spec), _slide(line), _slide(neg)]}, library)
    charts = _charts(prs)
    assert charts[0].chart.value_axis.minimum_scale == 0
    assert charts[1].chart.value_axis.minimum_scale is None  # line charts may zoom
    assert charts[2].chart.value_axis.minimum_scale is None  # negative values: automatic


def test_format_value():
    from pptx_core.charts_native import format_value

    assert format_value(1234.5, None) == "1,234.5"
    assert format_value(12, "0", signed=True) == "+12"
    assert format_value(-0.123, "0.0%") == "-12.3%"
    assert format_value(1234567, "#,##0") == "1,234,567"
    assert format_value(3.14159, "0.00") == "3.14"


def test_waterfall_crossing_zero_renders(library):
    plan = {
        "title": "WF",
        "slides": [_slide({"type": "waterfall", "categories": list("abcd"), "values": [5, -8, -2, 6]})],
    }
    prs, *_ = build(plan, library)
    chart = _charts(prs)[0].chart
    names = [s.name for s in chart.plots[0].series]
    assert names[0] == "Base" and "Decrease " in names


def test_axis_titles_and_explicit_title(library):
    spec = {
        "type": "line",
        "categories": CATS,
        "series": {"A": [1, 2, 3]},
        "title": "Trend",
        "y_title": "USD",
        "x_title": "Q",
    }
    prs, *_ = build({"title": "t", "slides": [_slide(spec)]}, library)
    chart = _charts(prs)[0].chart
    assert chart.has_title and chart.chart_title.text_frame.text == "Trend"
    assert chart.value_axis.axis_title.text_frame.text == "USD"
    assert chart.category_axis.axis_title.text_frame.text == "Q"


def test_scatter_axis_titles(library):
    spec = {"type": "scatter", "series": {"A": [[1, 2]]}, "x_title": "X", "y_title": "Y", "legend": False}
    prs, *_ = build({"title": "t", "slides": [_slide(spec)]}, library)
    chart = _charts(prs)[0].chart
    assert chart.has_legend is False
    assert chart.category_axis.axis_title.text_frame.text == "X"


def test_chart_placeholder_insert(tmp_path):
    """A layout CHART placeholder receives the chart via insert_chart."""
    import io
    import json

    from pptx import Presentation
    from pptx.enum.shapes import PP_PLACEHOLDER
    from pptx.oxml.ns import qn as _qn
    from pptx_core.library import Library

    prs = Presentation()
    layout = prs.slide_layouts[1]
    ph = next(p for p in layout.placeholders if p.placeholder_format.idx == 1)
    ph._element.nvSpPr.nvPr.find(_qn("p:ph")).set("type", "chart")
    assert ph.placeholder_format.type == PP_PLACEHOLDER.CHART
    buf = io.BytesIO()
    prs.save(buf)
    d = tmp_path / "t" / "ct"
    d.mkdir(parents=True)
    (d / "master.pptx").write_bytes(buf.getvalue())
    cat = {
        "template": "ct",
        "layouts": {
            "chart_slide": {
                "layout_index": 1,
                "use_when": "chart",
                "placeholders": {"title": {"idx": 0, "type": "text"}, "chart": {"idx": 1, "type": "chart"}},
            }
        },
    }
    (d / "catalog.json").write_text(json.dumps(cat))
    lib = Library(roots=[(tmp_path / "t", "user")])
    plan = {
        "title": "t",
        "slides": [
            {
                "layout": "chart_slide",
                "content": {
                    "title": "C",
                    "chart": {"type": "bar", "categories": ["a"], "series": {"s": [1]}},
                },
            }
        ],
    }
    out, *_ = build(plan, lib)
    frame = next(s for s in out.slides[0].shapes if s.has_chart)
    assert frame.is_placeholder


@pytest.mark.parametrize("ctype", ["combo", "heatmap"])
def test_build_chart_data_rejects_image_types(ctype):
    data = {
        "combo": {"categories": ["a"], "bars": {"b": [1]}, "lines": {"l": [1]}},
        "heatmap": {"x": ["a"], "y": ["b"], "values": [[1]]},
    }
    with pytest.raises(ValueError):
        build_chart_data(ChartAdapter.validate_python({"type": ctype, **data[ctype]}))
