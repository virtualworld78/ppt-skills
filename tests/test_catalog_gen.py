from __future__ import annotations

import io

from pptx import Presentation
from pptx_core.catalog_gen import (
    compact_catalog,
    describe_field,
    estimate_limits,
    generate_catalog,
    slugify,
    theme_minor_font,
    theme_palette,
    use_when_for,
)
from pptx_core.models import Catalog

from tests.conftest import fixture_pptx_bytes


def _prs():
    return Presentation(io.BytesIO(fixture_pptx_bytes(with_sample_slide=False)))


def test_slugify():
    assert slugify("Corporate 2026") == "corporate-2026"
    assert slugify("Title and Screenshot", "_") == "title_and_screenshot"
    assert slugify("Präsentation – Q3!") == "prasentation-q3"
    assert slugify("***") == "untitled"


def test_estimate_limits_formula():
    # 10in x 5in box, 18pt: floor((720/9.9)*(360/22.5)*0.75)=872 -> 870 ; bullets floor(360/31.5)=11 -> 8
    assert estimate_limits(914400 * 10, 914400 * 5, 18) == (870, 8)
    # tiny box clamps bullets to >= 3 and chars to >= 10
    assert estimate_limits(914400, 100000, 28) == (10, 3)


def test_generate_catalog_default_template():
    cat = generate_catalog(_prs(), "fixture", "Fixture")
    Catalog.model_validate(cat)
    layouts = cat["layouts"]
    assert list(layouts)[:3] == ["title_slide", "title_and_content", "section_header"]
    tc = layouts["title_and_content"]["placeholders"]
    assert tc["title"]["type"] == "text" and tc["title"]["idx"] == 0
    assert tc["content"]["type"] == "content" and tc["content"]["max_bullets"] >= 3
    assert "max_bullets" not in tc["title"]
    assert set(layouts["two_content"]["placeholders"]) == {"title", "left", "right"}
    pic = layouts["picture_with_caption"]["placeholders"]
    assert pic["picture"]["type"] == "picture" and "max_chars" not in pic["picture"]
    assert layouts["blank"]["enabled"] is False
    assert layouts["title_slide"]["placeholders"]["subtitle"]["max_chars"] > 0
    assert all(
        ph["max_chars"] % 10 == 0
        for lay in layouts.values()
        for ph in lay["placeholders"].values()
        if "max_chars" in ph
    )
    assert len(cat["chart_palette"]) == 6


def test_theme_extraction():
    prs = _prs()
    pal = theme_palette(prs)
    assert pal[0] == "#4F81BD" and len(pal) == 6
    assert theme_minor_font(prs) == "Calibri"


def test_use_when_heuristics():
    assert "Opening" in use_when_for("Title Slide")
    assert "comparison" in use_when_for("Two Content").lower()
    assert "divider" in use_when_for("Section Header")
    assert "screenshot" in use_when_for("Title and Screenshot").lower()
    assert use_when_for("Fancy Thing") == "General purpose layout: Fancy Thing"


def test_duplicate_layout_names_are_suffixed():
    prs = _prs()
    prs.slide_layouts[1].name = "Title Slide"
    cat = generate_catalog(prs, "x", "x")
    assert "title_slide" in cat["layouts"] and "title_slide_2" in cat["layouts"]


def test_compact_catalog_hides_disabled_layouts():
    cat = Catalog.model_validate(generate_catalog(_prs(), "fixture", "Fixture"))
    compact = compact_catalog(cat, {"logo": "Logo"}, [{"id": "fixture", "name": "Fixture"}], {"preview": True})
    assert "blank" not in compact["layouts"]
    assert compact["layouts"]["title_and_content"]["fields"]["content"].startswith("text|bullets|chart|table|image")
    assert compact["assets"] == {"logo": "Logo"}
    no_img = compact_catalog(cat, {}, [], {}, rendered_charts=False)
    assert "chart_image" not in no_img["formats"]


def test_describe_field():
    assert (
        describe_field("content", 450, 6) == "text|bullets|chart|table|image|kpis|steps, max 450 chars, max 6 bullets"
    )
    assert describe_field("picture", 0, 0) == "image"
