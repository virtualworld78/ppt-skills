"""Shared fixtures: fixture template from python-pptx's default template, isolated workspace, libraries."""

from __future__ import annotations

import io
import shutil
import sys
import zipfile
from pathlib import Path

import pytest
from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / "skill" / "sititech-pptx"
SCRIPTS = SKILL / "scripts"
FIXTURES = ROOT / "tests" / "fixtures"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

PRES_CT = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
POTX_CT = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
REAL_TEMPLATES = SKILL / "templates"

EXAMPLE_PLAN = {
    "title": "Q3 Business Review",
    "template": "fixture",
    "slides": [
        {
            "layout": "title_slide",
            "content": {"title": "Q3 Business Review", "subtitle": "Leadership update | October 2026"},
        },
        {
            "layout": "title_and_content",
            "content": {
                "title": "Revenue grew 12% on EMEA",
                "content": {
                    "type": "column",
                    "categories": ["Q1", "Q2", "Q3"],
                    "series": {"Revenue ($M)": [4.1, 4.4, 4.9]},
                    "data_labels": True,
                    "number_format": "0.0",
                    "source": "Finance, Sep 2026",
                },
            },
            "notes": "Emphasize EMEA contribution.",
        },
        {
            "layout": "title_and_content",
            "content": {
                "title": "EMEA leads all regions",
                "content": {
                    "columns": ["Region", "Revenue", "YoY"],
                    "rows": [
                        ["EMEA", "2.1M", "+18%"],
                        ["APJ", "1.5M", "+9%"],
                        ["Americas", "1.3M", "+6%"],
                        ["Total", "4.9M", "+12%"],
                    ],
                    "align": ["left", "right", "right"],
                    "total_row": True,
                    "highlight_rows": [0],
                },
            },
        },
    ],
}


def fixture_pptx_bytes(with_sample_slide: bool = True) -> bytes:
    """python-pptx default template, optionally with one sample slide (to test slide removal)."""
    prs = Presentation()
    if with_sample_slide:
        s = prs.slides.add_slide(prs.slide_layouts[0])
        s.shapes.title.text = "Sample slide that must be removed"
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def swap_content_type(data: bytes, old: str, new: str) -> bytes:
    src = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            blob = src.read(item.filename)
            if item.filename == "[Content_Types].xml":
                blob = blob.replace(old.encode(), new.encode())
            dst.writestr(item, blob)
    return out.getvalue()


def to_potx(data: bytes) -> bytes:
    return swap_content_type(data, PRES_CT, POTX_CT)


@pytest.fixture(autouse=True)
def workspace(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """Every test gets its own writable workspace and output folder."""
    work = tmp_path / "work"
    out = tmp_path / "out"
    work.mkdir()
    out.mkdir()
    monkeypatch.setenv("SITITECH_PPTX_WORK", str(work))
    monkeypatch.setenv("SITITECH_PPTX_OUTPUT", str(out))
    monkeypatch.delenv("SITITECH_PPTX_DEFAULT", raising=False)
    return work


@pytest.fixture
def tmp_templates(tmp_path: Path) -> Path:
    """``templates/fixture/master.pptx`` (folder style, no catalog.json)."""
    d = tmp_path / "templates"
    (d / "fixture").mkdir(parents=True)
    (d / "fixture" / "master.pptx").write_bytes(fixture_pptx_bytes())
    return d


@pytest.fixture
def library(tmp_templates: Path):
    from pptx_core.library import Library

    return Library(roots=[(tmp_templates, "user")], default_template="fixture")


@pytest.fixture
def entry(library):
    return library.get("fixture")


@pytest.fixture
def real_library():
    from pptx_core.library import Library

    return Library(roots=[(REAL_TEMPLATES, "bundled")])


def copy_real_template(dest: Path, name: str = "sititech-corporate") -> bool:
    src = REAL_TEMPLATES / name
    if not (src / "master.pptx").exists():
        return False
    shutil.copytree(src, dest / name)
    shared = REAL_TEMPLATES / "_shared_assets"
    if shared.is_dir() and not (dest / "_shared_assets").exists():
        shutil.copytree(shared, dest / "_shared_assets")
    return True
