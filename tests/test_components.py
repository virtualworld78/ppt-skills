from __future__ import annotations

from pptx.oxml.ns import qn
from pptx_core.components import GOOD, mix
from pptx_core.validator import validate_plan

from tests.helpers import build


def _slide(value, layout="title_only", title="A headline that states the takeaway"):
    return {"layout": layout, "content": {"title": title, "body": value}}


def test_kpi_cards_light_and_dark(real_library):
    kpis = {
        "kpis": [
            {"value": "$4.9M", "label": "Revenue", "delta": "+11%"},
            {"value": "3%", "label": "Churn", "delta": "-1 pt", "good": "down"},
        ]
    }
    for tid, dark in (("sititech-light", False), ("sititech-dark", True)):
        prs, stats, _ = build({"title": "t", "template": tid, "slides": [_slide(kpis)]}, real_library)
        assert stats.components == 1
        cards = [s for s in prs.slides[0].shapes if s.has_text_frame and "Revenue" in s.text_frame.text]
        assert len(cards) == 1
        alpha = cards[0]._element.spPr.find(f".//{qn('a:alpha')}")
        assert (alpha is not None) is dark
        churn = next(s for s in prs.slides[0].shapes if s.has_text_frame and "Churn" in s.text_frame.text)
        delta_run = churn.text_frame.paragraphs[2].runs[0]
        assert delta_run.text.startswith("\u25bc")  # down arrow, and down is good -> green-ish
        expected = mix(GOOD, "#FFFFFF", 0.35) if dark else GOOD
        assert "#" + str(delta_run.font.color.rgb) == expected


def test_steps_chevron_and_timeline(real_library):
    steps = [{"title": "Plan", "text": "Scope"}, {"title": "Build"}, {"title": "Run", "text": "Operate"}]
    prs, _, _ = build(
        {
            "title": "t",
            "template": "sititech-light",
            "slides": [_slide({"steps": steps}), _slide({"steps": steps, "style": "timeline"})],
        },
        real_library,
    )
    chevrons = [s for s in prs.slides[0].shapes if s.has_text_frame and s.text_frame.text in ("Plan", "Build", "Run")]
    assert len(chevrons) == 3
    timeline_texts = " ".join(s.text_frame.text for s in prs.slides[1].shapes if s.has_text_frame)
    assert "Plan" in timeline_texts and "Operate" in timeline_texts and "1" in timeline_texts


def test_component_limits(real_library):
    bad = {
        "title": "t",
        "template": "sititech-light",
        "slides": [
            _slide({"kpis": [{"value": "123456789", "label": "x"}]}),
            _slide({"steps": [{"title": "only one"}]}),
            _slide({"kpis": [{"value": "1"}, {"value": "2"}]}),
        ],
    }
    errs = "\n".join(validate_plan(bad, real_library, lambda r: None).errors)
    assert "1 KPI cards, need 2-4" in errs
    assert "has 9 chars, max 8" in errs
    assert "1 steps, need 3-6" in errs
    assert "invalid kpis" in errs


def test_text_field_rejects_components(real_library):
    plan = {
        "title": "t",
        "template": "sititech-light",
        "slides": [{"layout": "title_slide", "content": {"title": "x", "subtitle": {"kpis": []}}}],
    }
    assert "kpis not accepted by text field" in validate_plan(plan, real_library, lambda r: None).errors[0]


def test_mix():
    assert mix("#000000", "#FFFFFF", 0.5) == "#808080"
