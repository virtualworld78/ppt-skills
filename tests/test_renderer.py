from __future__ import annotations

import copy
import io
import json
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx_core.plan_store import embed_plan, read_plan, remove_plan
from pptx_core.renderer import AUTHOR

from tests.conftest import EXAMPLE_PLAN, FIXTURES
from tests.helpers import build, empty_placeholders, make_png


def test_example_plan_renders(library):
    prs, stats, _res = build(EXAMPLE_PLAN, library)
    assert len(prs.slides) == 3
    assert stats.charts_native == 1 and stats.tables == 1
    assert empty_placeholders(prs) == []
    assert prs.core_properties.author == AUTHOR
    assert prs.slides[1].notes_slide.notes_text_frame.text == "Emphasize EMEA contribution."


def test_embedded_plan_roundtrip(library):
    prs, _, _ = build(EXAMPLE_PLAN, library, embed=True)
    assert read_plan(prs) == EXAMPLE_PLAN
    embed_plan(prs, {"title": "v2", "slides": []})
    assert read_plan(prs)["title"] == "v2"
    buf = io.BytesIO()
    prs.save(buf)
    again = Presentation(io.BytesIO(buf.getvalue()))
    assert read_plan(again)["title"] == "v2"
    remove_plan(again)
    assert read_plan(again) is None


def test_image_from_path_contain_and_caption(library, tmp_path: Path):
    make_png(tmp_path / "shot.png", 1600, 900)
    plan = {
        "title": "t",
        "slides": [
            {
                "layout": "title_and_content",
                "content": {"title": "A screenshot slide", "content": {"image": "shot.png", "caption": "Dashboard"}},
            }
        ],
    }
    prs, stats, _ = build(plan, library, base_dir=tmp_path)
    assert stats.images == 1
    shapes = prs.slides[0].shapes
    pics = [s for s in shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
    assert len(pics) == 1
    assert abs(pics[0].width / pics[0].height - 16 / 9) < 0.01
    assert any(s.has_text_frame and s.text_frame.text == "Dashboard" for s in shapes)


def test_real_template_free_area_components(real_library):
    plan = json.loads((FIXTURES / "sample_plan.json").read_text(encoding="utf-8"))
    prs, stats, _res = build(plan, real_library)
    assert stats.components == 3 and stats.charts_native == 2 and stats.tables == 1
    kpi_slide = prs.slides[1]
    texts = [s.text_frame.text for s in kpi_slide.shapes if s.has_text_frame]
    assert any("$4.9M" in t and "Q3 revenue" in t for t in texts)
    assert empty_placeholders(prs) == []


def test_synthetic_area_accepts_bullets_and_chart(real_library):
    plan = {
        "title": "t",
        "template": "sititech-light",
        "slides": [
            {"layout": "title_only", "content": {"title": "Bullets in the free area", "body": ["One", "  Sub", "Two"]}},
            {
                "layout": "title_only",
                "content": {
                    "title": "Chart in the free area",
                    "body": {"type": "bar", "categories": ["a", "b"], "series": {"s": [1, 2]}},
                },
            },
        ],
    }
    prs, stats, _ = build(plan, real_library)
    assert stats.charts_native == 1
    box = next(s for s in prs.slides[0].shapes if s.has_text_frame and "One" in s.text_frame.text)
    assert box.text_frame.paragraphs[1].level == 1
    assert any(s.has_chart for s in prs.slides[1].shapes)


def test_plan_not_mutated_by_render(library):
    plan = copy.deepcopy(EXAMPLE_PLAN)
    build(plan, library)
    assert plan == EXAMPLE_PLAN
