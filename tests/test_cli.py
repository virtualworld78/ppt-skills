"""The CLI scripts exactly as Claude runs them (subprocess, JSON on stdout)."""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

import pytest

from tests.conftest import FIXTURES, ROOT, SCRIPTS

sys.path.insert(0, str(ROOT / "tools"))
import make_customer_templates
import make_sample_excel


def run(*args: str, ok: bool = True) -> dict:
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
    res = subprocess.run(
        [sys.executable, *args], cwd=SCRIPTS, env=env, capture_output=True, text=True, encoding="utf-8"
    )
    assert res.stdout, res.stderr
    data = json.loads(res.stdout)
    assert (res.returncode == 0) is ok, (res.returncode, data, res.stderr)
    return data


def test_check_env_and_catalog():
    assert run("check_env.py")["status"] == "ok"
    listing = run("catalog.py", "--list")
    assert listing["default"] == "sititech-corporate"
    cat = run("catalog.py", "--template", "sititech-dark")
    assert "kpis" in cat["formats"] and "title_only" in cat["layouts"]
    assert run("catalog.py", "--template", "ghost", ok=False)["status"] == "error"


def test_build_fix_then_ok(tmp_path: Path):
    plan = json.loads((FIXTURES / "sample_plan.json").read_text(encoding="utf-8"))
    bad = json.loads(json.dumps(plan))
    bad["slides"][1]["content"]["title"] = "x" * 80
    (tmp_path / "bad.json").write_text(json.dumps(bad), encoding="utf-8")
    fix = run("build_deck.py", str(tmp_path / "bad.json"), ok=False)
    assert fix["status"] == "fix" and "max 50" in fix["errors"][0]
    (tmp_path / "plan.json").write_text(json.dumps(plan), encoding="utf-8")
    out = tmp_path / "deck.pptx"
    res = run("build_deck.py", str(tmp_path / "plan.json"), "--out", str(out))
    assert res["status"] == "ok" and out.exists() and res["slides"] == 8
    assert "score" in res["review"]
    info = run("inspect_deck.py", str(out), "--plan-out", str(tmp_path / "back.json"), "--no-text")
    assert info["has_embedded_plan"] is True
    assert json.loads((tmp_path / "back.json").read_text(encoding="utf-8"))["slides"] == plan["slides"]


def test_register_customer_template_and_build(tmp_path: Path):
    make_customer_templates.OUT = tmp_path
    make_customer_templates.acme()
    reg = run("register_template.py", str(tmp_path / "Acme.potx"), "--default")
    assert reg["status"] == "ok" and reg["template"] == "acme" and reg["default"] is True
    assert reg["design_hint"]["recommended_mode"] == "layout"
    assert run("catalog.py")["template"] == "acme"  # session default switched
    plan = json.loads((FIXTURES / "acme_plan.json").read_text(encoding="utf-8"))
    (tmp_path / "plan.json").write_text(json.dumps(plan), encoding="utf-8")
    (tmp_path / "dashboard.png").write_bytes((FIXTURES / "dashboard.png").read_bytes())
    res = run("build_deck.py", str(tmp_path / "plan.json"), "--out", str(tmp_path / "acme.pptx"))
    assert res["status"] == "ok" and res["template"] == "acme" and res["stats"]["images"] == 1
    # curated catalog survives re-registration
    folder = Path(reg["folder"])
    (folder / "catalog.json").write_text(
        (folder / "catalog.generated.json").read_text(encoding="utf-8"), encoding="utf-8"
    )
    again = run("register_template.py", str(tmp_path / "Acme.potx"))
    assert again["catalog_source"] == "curated"


def test_excel_extract_edit(tmp_path: Path):
    xl = make_sample_excel.make(tmp_path / "sales.xlsx")
    res = run("excel_to_charts.py", str(xl), "--compact")
    assert res["status"] == "ok" and res["excel_charts"] and res["source_hint"] == "Source: sales.xlsx"
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
    txt = subprocess.run(
        [sys.executable, "extract.py", str(xl)], cwd=SCRIPTS, env=env, capture_output=True, text=True, encoding="utf-8"
    )
    assert "EMEA" in txt.stdout
    make_customer_templates.OUT = tmp_path
    make_customer_templates.nightfall()
    ops = tmp_path / "ops.json"
    ops.write_text(json.dumps([{"op": "replace_text", "find": "Sample", "replace": "Real"}]), encoding="utf-8")
    out = run("edit_deck.py", str(tmp_path / "Nightfall.pptx"), str(ops), "--out", str(tmp_path / "e.pptx"))
    assert out["status"] == "ok" and "replacement" in out["applied"][0]
    ops.write_text(json.dumps([{"op": "delete_slides", "slides": [9]}]), encoding="utf-8")
    assert run("edit_deck.py", str(tmp_path / "Nightfall.pptx"), str(ops), ok=False)["status"] == "fix"


@pytest.mark.skipif(not os.environ.get("RUN_PREVIEW"), reason="set RUN_PREVIEW=1 (needs LibreOffice or PowerPoint)")
def test_preview_cli(tmp_path: Path):
    plan = FIXTURES / "sample_plan.json"
    res = run("build_deck.py", str(plan), "--out", str(tmp_path / "d.pptx"), "--preview")
    assert Path(res["preview"]["contact_sheet"]).exists()
