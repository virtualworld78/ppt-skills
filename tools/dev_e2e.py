"""Dev end-to-end run: registers the fixture customer templates, builds decks on them and renders previews.

Usage: .venv/Scripts/python tools/dev_e2e.py   (outputs in ./output and ./.work)
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "skill" / "sititech-pptx" / "scripts"
FIX = ROOT / "tests" / "fixtures"
WORK = ROOT / ".work"
OUT = ROOT / "output"
ENV = {**os.environ, "SITITECH_PPTX_WORK": str(WORK), "SITITECH_PPTX_OUTPUT": str(OUT), "PYTHONIOENCODING": "utf-8"}

RENAME_FOR_DEFAULT_LAYOUTS = {
    "cover": "title_slide",
    "headline_only": "title_only",
    "headline_body": "title_and_content",
    "two_columns": "two_content",
    "compare": "comparison",
    "chapter_divider": "section_header",
}


def run(*args: str) -> dict:
    res = subprocess.run(
        [sys.executable, *args], cwd=SCRIPTS, env=ENV, capture_output=True, text=True, encoding="utf-8"
    )
    try:
        return json.loads(res.stdout)
    except ValueError:
        print(res.stdout, res.stderr)
        raise


def main() -> None:
    WORK.mkdir(exist_ok=True)
    OUT.mkdir(exist_ok=True)
    shutil.copy(FIX / "dashboard.png", WORK / "dashboard.png")
    for name in ("Acme.potx", "Nightfall.pptx"):
        r = run("register_template.py", str(FIX / "customer" / name))
        print(name, r["status"], r.get("design_hint"), "usable layouts:", r.get("layouts_usable"))

    plan = json.loads((FIX / "acme_plan.json").read_text(encoding="utf-8"))
    r = run("build_deck.py", str(FIX / "acme_plan.json"), "--out", str(OUT / "acme.pptx"), "--preview")
    print("acme:", r["status"], r.get("review", {}).get("score"), r.get("errors"))

    plan["template"] = "nightfall"
    for s in plan["slides"]:
        s["layout"] = RENAME_FOR_DEFAULT_LAYOUTS.get(s["layout"], s["layout"])
    night = WORK / "night_plan.json"
    night.write_text(json.dumps(plan), encoding="utf-8")
    r = run("build_deck.py", str(night), "--out", str(OUT / "night.pptx"), "--preview")
    print("nightfall:", r["status"], r.get("review", {}).get("score"), r.get("errors"))

    r = run("inspect_deck.py", str(FIX / "customer" / "PurpleSampleDeck.pptx"), "--no-layouts")
    print("prototype hint:", r.get("design_hint", "n/a"), [len(s["shapes"]) for s in r["slides"]])
    ops = [
        {"op": "duplicate_slide", "slide": 2, "to": 3},
        {"op": "set_text", "slide": 1, "shape": 3, "text": "Customer success strategy 2027"},
        {"op": "set_text", "slide": 1, "shape": 4, "text": "Board of directors | November 2026"},
        {
            "op": "replace_text",
            "find": "Slide headline goes here",
            "replace": "Three pillars drive renewals",
            "slides": [2],
        },
        {
            "op": "replace_text",
            "find": "Slide headline goes here",
            "replace": "Execution plan by pillar",
            "slides": [3],
        },
        {"op": "set_notes", "slide": 2, "text": "Talk track for the pillars."},
        {"op": "move_slide", "slide": 4, "to": 2},
    ]
    ops_file = WORK / "proto_ops.json"
    ops_file.write_text(json.dumps(ops), encoding="utf-8")
    r = run(
        "edit_deck.py",
        str(FIX / "customer" / "PurpleSampleDeck.pptx"),
        str(ops_file),
        "--out",
        str(OUT / "proto.pptx"),
        "--preview",
    )
    print("prototype edit:", r["status"], r.get("applied") or r.get("errors"))


if __name__ == "__main__":
    main()
