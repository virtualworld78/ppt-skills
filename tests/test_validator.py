from __future__ import annotations

import copy
import re

import pytest
from pptx_core.models import CategoryChart, Table
from pptx_core.validator import (
    bullet_level,
    chart_problems,
    table_problems,
    text_stats,
    validate_plan,
)

from tests.conftest import EXAMPLE_PLAN

ERR_RE = re.compile(r"^(Slide \d+ \([^)]+\)|Deck)\.\w+: [^\n]+\. [^\n]+\.$")
KNOWN = {"shot.png": (1920, 1080), "tiny.png": (100, 50)}


def lookup(ref: str):
    size = KNOWN.get(ref)
    return (ref, size) if size else None


def run(plan, library, **kw):
    return validate_plan(plan, library, lookup, **kw)


def ts(title="Headline"):
    return {"layout": "title_slide", "content": {"title": title}}


def tc(content, title="Headline"):
    return {"layout": "title_and_content", "content": {"title": title, "content": content}}


def test_example_plan_ok(library):
    res = run(EXAMPLE_PLAN, library)
    assert res.ok, res.errors
    assert [s.layout_id for s in res.slides] == ["title_slide", *["title_and_content"] * 2]
    kinds = [s.fields["content"].kind for s in res.slides[1:]]
    assert kinds == ["chart", "table"]
    assert res.slides[1].notes == "Emphasize EMEA contribution."
    assert res.template_id == "fixture"


def test_at13_all_six_errors_reported(library):
    plan = {
        "title": "Broken",
        "slides": [
            {"layout": "no_such_layout", "content": {"title": "x"}},
            {"layout": "title_slide", "content": {"title": "Hi", "body": "unknown field"}},
            tc([f"b{i}" for i in range(20)]),
            tc({"type": "column", "categories": ["a", "b", "c"], "series": {"S": [1, 2]}}),
            tc({"columns": ["A", "B"], "rows": [["x", "y"]] * 18}),
            tc({"image": "missing.png"}),
        ],
    }
    res = run(plan, library)
    assert not res.ok
    assert len(res.errors) == 6, res.errors
    for e in res.errors:
        assert ERR_RE.match(e), e
    joined = "\n".join(res.errors)
    assert "Slide 1 (no_such_layout).layout: unknown layout 'no_such_layout'" in joined
    assert "Slide 2 (title_slide).body: unknown field 'body'. Use one of: title, subtitle." in joined
    assert "Slide 3 (title_and_content).content: 20 bullets, max" in joined
    assert "series 'S' has 2 values but 3 categories" in joined
    assert "Slide 5 (title_and_content).content: table has 18 rows, need 1-15. Split across two slides." in joined
    assert "Slide 6 (title_and_content).content: image 'missing.png' not found or not a readable image." in joined
    assert res.slides == []


def test_errors_capped_at_20(library):
    plan = {"title": "t", "slides": [{"layout": "nope"} for _ in range(30)]}
    assert len(run(plan, library).errors) == 20


def test_deck_level_errors(library):
    assert "Deck.title: title is required" in run({"slides": [ts()]}, library).errors[0]
    res = run({"title": "t", "slides": []}, library)
    assert res.errors[0].startswith("Deck.slides: 0 slides, need 1-40")
    res = run({"title": "t", "slides": [ts()] * 3}, library, max_slides=2)
    assert "3 slides, need 1-2" in res.errors[0]
    res = run({"title": "t", "template": "ghost", "slides": [ts()]}, library)
    assert res.errors == ["Deck.template: unknown template 'ghost'. Use one of: fixture."]
    assert not run("nope", library).ok


def test_title_required_and_type_checks(library):
    plan = {
        "title": "t",
        "slides": [
            {"layout": "title_slide", "content": {"subtitle": "no title"}},
            {
                "layout": "title_slide",
                "content": {"title": {"type": "pie", "categories": ["a"], "series": {"s": [1]}}},
            },
            {"layout": "title_slide", "content": {"title": 42}},
            {"layout": "title_slide", "content": {"title": "x"}, "extra": 1},
            {"layout": "title_slide", "content": "oops"},
            {"layout": "title_slide", "content": {"title": "x"}, "notes": 5},
            "not a slide",
            {"content": {}},
        ],
    }
    errs = run(plan, library).errors
    joined = "\n".join(errs)
    assert "Slide 1 (title_slide).title: title is required. Add a title." in joined
    assert "Slide 2 (title_slide).title: chart not accepted by text field. Use text or bullets." in joined
    assert "Slide 3 (title_slide).title: unrecognized value" in joined
    assert "Slide 4 (title_slide).extra: unknown key" in joined
    assert "Slide 5 (title_slide).content: content must be an object" in joined
    assert "Slide 6 (title_slide).notes: notes must be a string" in joined
    assert "Slide 7 (?).slide: slide must be an object" in joined
    assert "Slide 8 (?).layout: missing layout" in joined
    for e in errs:
        assert ERR_RE.match(e), e


def test_text_limits_and_warnings(library, entry):
    max_chars = entry.catalog.layouts["title_slide"].placeholders["title"].max_chars
    res = run({"title": "t", "slides": [ts("x" * (max_chars + 1))]}, library)
    assert f"text has {max_chars + 1} chars, max {max_chars}" in res.errors[0]
    res = run({"title": "t", "slides": [ts("x" * max_chars)]}, library)
    assert res.ok and any("text uses" in w for w in res.warnings)
    res = run({"title": "t", "slides": [ts(), tc(["a", "        too deep"])]}, library)
    assert "bullet indented 5 levels, max 4" in res.errors[0]


def test_warnings(library):
    plan = {
        "title": "t",
        "slides": [
            tc({"type": "combo", "categories": ["a"], "bars": {"b": [1]}, "lines": {"l": [2]}}),
            tc({"image": "tiny.png"}),
            *[ts() for _ in range(25)],
        ],
    }
    res = run(plan, library)
    assert res.ok, res.errors
    w = "\n".join(res.warnings)
    assert "Slide 1 (title_and_content).content: combo chart rendered as image (not editable)" in w
    assert "first slide is not a title layout" in w
    assert "Deck has 27 slides" in w
    assert "upscaled more than 1.5x" in w


def test_rendered_charts_disabled(library):
    plan = {"title": "t", "slides": [tc({"type": "heatmap", "x": ["a"], "y": ["b"], "values": [[1]]})]}
    res = run(plan, library, rendered_charts_enabled=False)
    assert "heatmap charts are disabled" in res.errors[0]


def test_picture_field_accepts_asset_string(tmp_templates):
    from PIL import Image
    from pptx_core.library import Library

    shared = tmp_templates / "_shared_assets"
    shared.mkdir()
    Image.new("RGB", (800, 600), "blue").save(shared / "logo.png")
    lib = Library(roots=[(tmp_templates, "user")])
    slide = {"layout": "picture_with_caption", "content": {"title": "Pic", "picture": "logo"}}
    res = run({"title": "t", "slides": [ts(), slide]}, lib)
    assert res.ok, res.errors
    fv = res.slides[1].fields["picture"]
    assert fv.is_asset and fv.value.image == "logo" and fv.image_size == (800, 600)
    slide["content"]["picture"] = "missing_asset"
    assert "image 'missing_asset' not found" in run({"title": "t", "slides": [slide]}, lib).errors[0]
    slide["content"]["picture"] = ["bullets"]
    assert "bullets not accepted by picture field. Use image." in run({"title": "t", "slides": [slide]}, lib).errors[0]


@pytest.mark.parametrize(
    ("chart", "expected"),
    [
        (
            {"type": "column", "categories": [str(i) for i in range(13)], "series": {"s": [1] * 13}},
            "13 categories",
        ),
        ({"type": "line", "categories": [str(i) for i in range(30)], "series": {"s": [1] * 30}}, None),
        ({"type": "column", "categories": ["a"], "series": {str(i): [1] for i in range(7)}}, "7 series"),
        ({"type": "pie", "categories": ["a"], "series": {"x": [1], "y": [2]}}, "exactly 1 series"),
        ({"type": "pie", "categories": ["a"], "series": {"x": [-1]}}, "0 or positive"),
        ({"type": "scatter", "series": {"s": [[1, 2]] * 201}}, "201 points"),
        ({"type": "bubble", "series": {"s": [[1, 2, -3]]}}, "bubble sizes"),
        ({"type": "waterfall", "categories": ["a", "b"], "values": [1], "totals": [5]}, "1 values but 2"),
        ({"type": "waterfall", "categories": ["a"], "values": [1], "totals": [5]}, "totals index 5"),
        ({"type": "combo", "categories": ["a"], "bars": {"b": [1]}}, "at least one bar and one line"),
        ({"type": "heatmap", "x": ["a"] * 21, "y": ["b"], "values": [[1] * 21]}, "max 20 x 20"),
        ({"type": "heatmap", "x": ["a", "b"], "y": ["c"], "values": [[1]]}, "one row per y label"),
        (
            {"type": "gantt", "tasks": [{"name": "t", "start": "2026-02-01", "end": "2026-01-01"}]},
            "starts after",
        ),
        ({"type": "gantt", "tasks": [{"name": "t", "start": "Feb 1", "end": "2026-01-01"}]}, "invalid dates"),
        (
            {"type": "gantt", "tasks": [{"name": "t", "start": "2026-01-01", "end": "2026-01-02"}] * 26},
            "26 tasks",
        ),
    ],
)
def test_chart_limits(chart, expected):
    from pptx_core.models import ChartAdapter

    problems = chart_problems(ChartAdapter.validate_python(chart))
    if expected is None:
        assert problems == []
    else:
        assert any(expected in p for p, _ in problems), problems


def test_chart_schema_errors(library):
    res = run({"title": "t", "slides": [tc({"type": "radar"})]}, library)
    assert "unknown chart type 'radar'" in res.errors[0]
    res = run({"title": "t", "slides": [tc({"type": "bar", "categories": ["a"], "series": {"s": ["x"]}})]}, library)
    assert "invalid bar chart" in res.errors[0]
    assert ERR_RE.match(res.errors[0])


def test_table_limits():
    t = Table(columns=list("ABCDEFGHI"), rows=[list("123456789")])
    assert any("9 columns" in p for p, _ in table_problems(t))
    t = Table(
        columns=["A", "B"],
        rows=[["1"], ["x" * 81, "2"]],
        align=["left"],
        col_widths=[1, 0],
        highlight_rows=[4],
    )
    probs = " | ".join(p for p, _ in table_problems(t))
    assert "row 0 has 1 cells" in probs
    assert "81 chars" in probs
    assert "align has 1 entries" in probs
    assert "col_widths must be positive" in probs
    assert "highlight_rows index 4" in probs
    assert table_problems(Table(columns=["A"], rows=[[1.5]])) == []


def test_invalid_table_and_image_values(library):
    res = run({"title": "t", "slides": [tc({"columns": ["A"], "rows": [[{"x": 1}]]})]}, library)
    assert "invalid table" in res.errors[0]
    res = run({"title": "t", "slides": [tc({"image": "shot.png", "fit": "stretch"})]}, library)
    assert "invalid image" in res.errors[0]


def test_text_helpers():
    assert bullet_level("    x") == 2
    assert text_stats("bullets", ["ab", "  cd"]) == (4, 2, 1)
    assert text_stats("text", " hello\nworld ") == (11, 2, 0)
    assert CategoryChart(type="bar", categories=[1, 2], series={"s": [1, 2]}).categories == ["1", "2"]


def test_control_characters_are_fix_errors(library):
    chart = {"type": "bar", "categories": ["a\x01"], "series": {"s": [1]}}
    plan = {"title": "Bad\x02", "slides": [tc(chart), {**ts(), "notes": "n\x00"}]}
    errs = "\n".join(run(plan, library).errors)
    assert "Deck.title: title contains control characters" in errs
    assert "Slide 1 (title_and_content).content: value contains control characters" in errs
    assert "Slide 2 (title_slide).notes: notes contain control characters" in errs
    assert run({"title": "ok", "slides": [tc("tab\tand\nnewline ok")]}, library).ok


def test_plan_is_not_mutated(library):
    plan = copy.deepcopy(EXAMPLE_PLAN)
    run(plan, library)
    assert plan == EXAMPLE_PLAN
