from __future__ import annotations

import io
import sys
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt
from pptx_core.edit import EditError, apply_ops
from pptx_core.inspect_deck import inspect
from pptx_core.plan_store import read_plan

from tests.conftest import EXAMPLE_PLAN, ROOT
from tests.helpers import build, make_png

sys.path.insert(0, str(ROOT / "tools"))
import make_customer_templates


@pytest.fixture
def deck(tmp_path: Path) -> Path:
    """A plain deck: styled title, split-run body, a chart, a table and a picture."""
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "Old title 2025"
    tf = s.placeholders[1].text_frame
    p = tf.paragraphs[0]
    r1, r2 = p.add_run(), p.add_run()
    r1.text, r2.text = "Revenue in 20", "25 grew"
    r1.font.bold = True
    r1.font.size = Pt(28)
    s2 = prs.slides.add_slide(prs.slide_layouts[5])
    s2.shapes.title.text = "Chart slide"
    data = CategoryChartData()
    data.categories = ["a", "b"]
    data.add_series("S", [1, 2])
    s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2), Inches(6), Inches(4), data)
    t = s2.shapes.add_table(2, 2, Inches(7), Inches(2), Inches(2), Inches(1)).table
    t.cell(0, 0).text = "H"
    pic_path = make_png(tmp_path / "p.png", 400, 300, "blue")
    s2.shapes.add_picture(str(pic_path), Inches(7), Inches(4), Inches(2), Inches(1.5))
    path = tmp_path / "deck.pptx"
    prs.save(path)
    return path


def _open(data: bytes) -> Presentation:
    return Presentation(io.BytesIO(data))


def test_replace_text_across_runs_keeps_first_run_format(deck: Path):
    data, log = apply_ops(deck, [{"op": "replace_text", "find": "2025", "replace": "2026"}])
    prs = _open(data)
    assert prs.slides[0].shapes.title.text_frame.text == "Old title 2026"
    body = prs.slides[0].placeholders[1].text_frame.paragraphs[0]
    assert body.runs[0].text == "Revenue in 2026 grew" and body.runs[0].font.bold
    assert "2 replacement" in log[0]


def test_set_text_keeps_formatting_and_levels(deck: Path):
    data, _ = apply_ops(deck, [{"op": "set_text", "slide": 1, "shape": "ph:1", "bullets": ["A", "  B"]}])
    paras = _open(data).slides[0].placeholders[1].text_frame.paragraphs
    assert [p.runs[0].text for p in paras] == ["A", "B"]
    assert paras[1].level == 1
    assert paras[0].runs[0].font.size == Pt(28)


def test_duplicate_slide_copies_chart_with_own_part(deck: Path):
    data, _ = apply_ops(deck, [{"op": "duplicate_slide", "slide": 2, "to": 1}])
    prs = _open(data)
    assert len(prs.slides) == 3
    first, last = prs.slides[0], prs.slides[2]
    c1 = next(s for s in first.shapes if s.has_chart)
    c2 = next(s for s in last.shapes if s.has_chart)
    assert c1.chart.part is not c2.chart.part
    assert c1.chart.part.chart_workbook.xlsx_part is not None
    assert any(s.shape_type == 13 for s in first.shapes)  # picture copied


def test_update_chart_table_image(deck: Path, tmp_path: Path):
    info = inspect(deck)
    shapes = {s["kind"]: s for s in info["slides"][1]["shapes"]}
    make_png(tmp_path / "new.png", 800, 300, "green")
    ops = [
        {
            "op": "update_chart",
            "slide": 2,
            "shape": shapes["chart"]["id"],
            "categories": ["x", "y", "z"],
            "series": {"S": [3, 4, 5]},
        },
        {"op": "update_table", "slide": 2, "shape": shapes["table"]["name"], "rows": [["New header", "2"]]},
        {"op": "replace_image", "slide": 2, "shape": shapes["picture"]["id"], "image": str(tmp_path / "new.png")},
    ]
    prs = _open(apply_ops(deck, ops)[0])
    s = prs.slides[1]
    chart = next(x for x in s.shapes if x.has_chart).chart
    assert list(chart.plots[0].categories) == ["x", "y", "z"]
    assert next(x for x in s.shapes if x.has_table).table.cell(0, 0).text == "New header"


def test_delete_move_notes_and_errors(deck: Path):
    prs = _open(apply_ops(deck, [{"op": "move_slide", "slide": 2, "to": 1}, {"op": "set_notes", "slide": 1, "text": "N"},
                                 {"op": "delete_slides", "slides": [2]}])[0])  # fmt: skip
    assert len(prs.slides) == 1 and prs.slides[0].shapes.title.text == "Chart slide"
    assert prs.slides[0].notes_slide.notes_text_frame.text == "N"
    with pytest.raises(EditError, match=r"op 1 \(set_text\): slide 9 does not exist"):
        apply_ops(deck, [{"op": "set_text", "slide": 9, "shape": "title", "text": "x"}])
    with pytest.raises(EditError, match="shape 'nope' not found"):
        apply_ops(deck, [{"op": "set_text", "slide": 1, "shape": "nope", "text": "x"}])
    with pytest.raises(EditError, match="unknown op"):
        apply_ops(deck, [{"op": "explode"}])


def test_add_slide_uses_deck_layouts(deck: Path):
    ops = [{"op": "add_slide", "layout": "title_only", "position": 1,
            "content": {"title": "KPIs from deck layouts", "body": {"kpis": [{"value": "1", "label": "a"}, {"value": "2", "label": "b"}]}}}]  # fmt: skip
    prs = _open(apply_ops(deck, ops)[0])
    assert len(prs.slides) == 3
    assert prs.slides[0].shapes.title.text == "KPIs from deck layouts"


def test_edits_remove_embedded_plan(library, tmp_path: Path):
    prs, _, _ = build(EXAMPLE_PLAN, library, embed=True)
    path = tmp_path / "built.pptx"
    prs.save(path)
    assert inspect(path)["has_embedded_plan"] is True
    data, _ = apply_ops(path, [{"op": "set_notes", "slide": 1, "text": "x"}])
    assert read_plan(_open(data)) is None


def test_prototype_mode_hint_and_rebuild(tmp_path: Path):
    make_customer_templates.OUT = tmp_path
    make_customer_templates.prototype_deck()
    src = tmp_path / "PurpleSampleDeck.pptx"
    info = inspect(src)
    assert info["design_hint"]["recommended_mode"] == "prototype"
    title_box = info["slides"][0]["shapes"][1]
    ops = [
        {"op": "duplicate_slide", "slide": 2},
        {"op": "set_text", "slide": 1, "shape": title_box["id"], "text": "New cover"},
    ]
    prs = _open(apply_ops(src, ops)[0])
    assert len(prs.slides) == 4
    assert any(s.has_text_frame and s.text_frame.text == "New cover" for s in prs.slides[0].shapes)
