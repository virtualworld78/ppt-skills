from __future__ import annotations

import io
import json
import sys
from pathlib import Path

import pytest
from pptx import Presentation
from pptx_core.catalog_gen import all_layouts, generate_catalog
from pptx_core.library import Library, TemplateError, build_entry, to_pptx_bytes

from tests.conftest import REAL_TEMPLATES, ROOT, fixture_pptx_bytes, to_potx

sys.path.insert(0, str(ROOT / "tools"))
import make_customer_templates


@pytest.fixture(scope="module")
def customer_dir(tmp_path_factory) -> Path:
    out = tmp_path_factory.mktemp("customer")
    make_customer_templates.OUT = out
    make_customer_templates.acme()
    make_customer_templates.nightfall()
    make_customer_templates.prototype_deck()
    return out


def test_bundled_templates_load(real_library):
    assert real_library.ids() == ["sititech-corporate", "sititech-dark", "sititech-light"]
    assert real_library.default_id() == "sititech-corporate"
    for tid in real_library.ids():
        e = real_library.get(tid)
        assert e.catalog_source == "curated"
        assert len(e.enabled_layouts()) == 14
        body = e.catalog.layouts["title_only"].placeholders["body"]
        assert body.idx == -1 and body.area and len(body.area) == 4
        assert not e.warnings, e.warnings
    corp = real_library.get("sititech-corporate")
    assert corp.catalog.layouts["title_slide"].dark is True
    assert corp.catalog.layouts["title_and_content"].dark is False
    assert all(s.dark for s in real_library.get("sititech-dark").catalog.layouts.values())


def test_potx_and_pptm_conversion_strips_slides(tmp_path: Path):
    raw = to_potx(fixture_pptx_bytes())
    prs = Presentation(io.BytesIO(to_pptx_bytes(raw)))
    assert len(prs.slides) == 1
    e = build_entry("x", raw, origin="user", master=tmp_path / "x.potx")
    assert len(Presentation(io.BytesIO(e.pptx_bytes)).slides) == 0


def test_not_a_pptx_raises(tmp_path: Path):
    with pytest.raises(TemplateError):
        build_entry("x", b"not a zip", origin="user", master=tmp_path / "x.pptx")


def test_generated_catalog_written_to_workspace(tmp_templates: Path, workspace: Path):
    e = Library(roots=[(tmp_templates, "user")]).get("fixture")
    assert e.catalog_source == "generated"
    assert (tmp_templates / "fixture" / "catalog.generated.json").exists()


def test_bundled_generated_catalog_goes_to_workspace(tmp_path: Path, workspace: Path):
    root = tmp_path / "bundled"
    root.mkdir()
    (root / "drop.pptx").write_bytes(fixture_pptx_bytes())
    e = Library(roots=[(root, "bundled")]).get("drop")
    assert e.catalog_path == workspace / "catalogs" / "drop.catalog.generated.json"
    assert not (root / "drop.catalog.generated.json").exists()


def test_curated_catalog_precedence(tmp_templates: Path):
    lib = Library(roots=[(tmp_templates, "user")])
    gen = json.loads(json.dumps(generate_catalog(Presentation(io.BytesIO(fixture_pptx_bytes())), "fixture", "F")))
    gen["layouts"] = {"cover": {**gen["layouts"]["title_slide"], "use_when": "Cover"}}
    gen["rules"] = ["Use sentence case"]
    (tmp_templates / "fixture" / "catalog.json").write_text(json.dumps(gen), encoding="utf-8")
    e = Library(roots=[(tmp_templates, "user")]).get("fixture")
    assert e.catalog_source == "curated" and list(e.enabled_layouts()) == ["cover"]
    assert e.catalog.rules == ["Use sentence case"]
    assert lib is not None


def test_user_templates_override_and_default(tmp_path: Path):
    a, b = tmp_path / "a", tmp_path / "b"
    for d in (a, b):
        (d / "same").mkdir(parents=True)
        (d / "same" / "master.pptx").write_bytes(fixture_pptx_bytes())
    lib = Library(roots=[(a, "bundled"), (b, "user")], default_template="same")
    assert lib.get().origin == "user"
    with pytest.raises(KeyError):
        lib.get("ghost")


def test_customer_light_template_catalog(customer_dir: Path):
    e = build_entry("acme", (customer_dir / "Acme.potx").read_bytes(), origin="user", master=customer_dir / "Acme.potx")
    layouts = e.enabled_layouts()
    assert {"cover", "headline_body", "two_columns", "headline_only", "chapter_divider"} <= set(layouts)
    assert set(layouts["two_columns"].placeholders) == {"title", "left", "right"}
    assert layouts["headline_only"].placeholders["body"].idx == -1
    assert "subtitle" in layouts["chapter_divider"].placeholders
    assert "title_and_vertical_text" not in layouts and "vertical_title_and_text" not in layouts
    assert e.palette[:2] == ["#C8102E", "#1D3557"] and e.font == "Arial"
    assert all(v.placeholders["title"].max_chars for v in layouts.values() if "title" in v.placeholders)
    assert not any(v.dark for v in layouts.values())


def test_customer_dark_template_detected(customer_dir: Path):
    path = customer_dir / "Nightfall.pptx"
    e = build_entry("night", path.read_bytes(), origin="user", master=path)
    assert all(v.dark for v in e.enabled_layouts().values())
    assert len(Presentation(io.BytesIO(e.pptx_bytes)).slides) == 0


def test_all_layouts_flat_index():
    prs = Presentation(io.BytesIO(fixture_pptx_bytes()))
    assert len(all_layouts(prs)) == len(prs.slide_layouts)


def test_real_template_files_present():
    assert (REAL_TEMPLATES / "sititech-corporate" / "master.pptx").exists()
