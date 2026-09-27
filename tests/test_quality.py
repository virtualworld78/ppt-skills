from __future__ import annotations

from pptx_core.quality import review
from pptx_core.validator import validate_plan


def _res(slides, library):
    res = validate_plan({"title": "t", "slides": slides}, library, lambda r: None)
    assert res.ok, res.errors
    return res


def test_findings(library):
    chart = {"type": "column", "categories": ["a", "b"], "series": {"s": [1, 2]}}
    slides = [
        {"layout": "title_slide", "content": {"title": "Deck"}},
        {"layout": "title_and_content", "content": {"title": "Revenue", "content": chart}},
        *[
            {
                "layout": "title_and_content",
                "content": {"title": f"Point number {i} is a sentence", "content": ["a", "b"]},
            }
            for i in range(3)
        ],
        {
            "layout": "title_and_content",
            "content": {"title": "Data needed for churn slide", "content": ["Churn [Q3 churn]"]},
        },
    ]
    r = review(_res(slides, library))
    joined = "\n".join(r["findings"])
    assert "title 'Revenue' is a label" in joined
    assert "chart has no source" in joined
    assert "three text-only slides in a row" in joined
    assert "closing" in joined
    assert r["needs_data"] == ["Slide 6: [Q3 churn]"]
    assert 0 <= r["score"] < 100


def test_clean_deck_scores_high(library):
    chart = {"type": "column", "categories": ["a", "b"], "series": {"s": [1, 2]}, "source": "Finance"}
    slides = [
        {"layout": "title_slide", "content": {"title": "Deck"}},
        {
            "layout": "title_and_content",
            "content": {"title": "Revenue grew 12% on EMEA deals", "content": chart},
            "notes": "n",
        },
        {
            "layout": "title_and_content",
            "content": {"title": "Next steps for leadership", "content": ["Approve plan"]},
            "notes": "n",
        },
    ]
    r = review(_res(slides, library))
    assert r["findings"] == [] and r["score"] == 100
