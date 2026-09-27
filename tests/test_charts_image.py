from __future__ import annotations

import datetime as dt
import io
import sys

import pytest
from PIL import Image
from pptx_core.charts_image import DPI, render_chart, resolve_font
from pptx_core.models import ChartAdapter

from tests.helpers import build

COMBO = {
    "type": "combo",
    "categories": ["Q1", "Q2", "Q3"],
    "bars": {"Revenue": [4.1, 4.4, 4.9]},
    "lines": {"Margin %": [0.21, 0.23, 0.25]},
}
HEATMAP = {
    "type": "heatmap",
    "x": ["Mon", "Tue", "Wed"],
    "y": ["EMEA", "APJ"],
    "values": [[1, 2, 3], [4, 5, 6]],
}
GANTT = {
    "type": "gantt",
    "tasks": [
        {"name": "Design", "start": "2026-01-05", "end": "2026-02-15", "group": "Phase 1"},
        {"name": "Build", "start": "2026-02-01", "end": "2026-04-30", "group": "Phase 2"},
        {"name": "Launch", "start": "2026-05-01", "end": "2026-05-01"},
    ],
}
PALETTE = ["#20A8E1", "#0B4F6C", "#F28C28", "#7FD3F4", "#5B6B73", "#3BB273"]


def _png(chart: dict, w=914400 * 8, h=914400 * 4, **kw) -> Image.Image:
    data = render_chart(ChartAdapter.validate_python(chart), w, h, PALETTE, "Calibri", **kw)
    return Image.open(io.BytesIO(data))


@pytest.mark.parametrize("chart", [COMBO, HEATMAP, GANTT], ids=["combo", "heatmap", "gantt"])
def test_png_size_matches_placeholder_aspect(chart):
    im = _png(chart)
    assert im.format == "PNG"
    assert im.size == (8 * DPI, 4 * DPI)
    assert im.mode == "RGBA"
    assert im.getpixel((1, 1))[3] == 0  # transparent background


def test_palette_used():
    im = _png(COMBO).convert("RGBA")
    colors = {c[:3] for _, c in im.getcolors(maxcolors=1_000_000)}
    assert (0x20, 0xA8, 0xE1) in colors  # bars in palette[0]


def test_gantt_today_line_and_big_combo():
    im = _png(GANTT, today=dt.date(2026, 3, 1)).convert("RGBA")
    colors = {c[:3] for _, c in im.getcolors(maxcolors=1_000_000)}
    assert (0x7F, 0xD3, 0xF4) in colors  # today line in palette[3]
    big = {"type": "combo", "categories": ["a", "b"], "bars": {"x": [1000, 2000]}, "lines": {"y": [1, 2]}}
    assert _png(big).size[0] > 0


def test_heatmap_without_annotations_and_formats():
    big = {
        "type": "heatmap",
        "x": [str(i) for i in range(10)],
        "y": [str(i) for i in range(7)],
        "values": [[i * j for i in range(10)] for j in range(7)],
    }
    assert _png(big).size[0] > 0
    pct = {**HEATMAP, "number_format": "0.0%"}
    assert _png(pct).size[0] > 0


def test_font_fallback():
    assert resolve_font("Definitely Not A Font 123") == "DejaVu Sans"
    assert resolve_font(None) == "DejaVu Sans"


def test_no_pyplot_imported():
    assert "matplotlib.pyplot" not in sys.modules


def test_at07_inserted_at_placeholder_bounds(library, entry):
    slides = [
        {"layout": "title_and_content", "content": {"title": t, "content": c}}
        for t, c in (("Combo", COMBO), ("Heat", HEATMAP), ("Plan", GANTT))
    ]
    prs, stats, res = build({"title": "Img charts", "slides": slides}, library)
    assert stats.charts_image == 3
    assert sum("rendered as image (not editable)" in w for w in res.warnings) == 3
    bounds = entry.bounds[1][1]
    for slide in prs.slides:
        pics = [s for s in slide.shapes if s.shape_type == 13]
        assert len(pics) == 1
        p = pics[0]
        assert (p.left, p.top, p.width, p.height) == bounds
