#!/usr/bin/env python3
"""Validate a slide plan (JSON) and render an on-brand .pptx.

Usage:
  python build_deck.py plan.json [--out /mnt/user-data/outputs/Q3-review.pptx] [--preview]
  python build_deck.py - < plan.json

Plan: {"title": str, "template"?: str, "slides": [{"layout": id, "content": {field: value}, "notes"?: str}]}

Output JSON:
  {"status": "ok", "file", "slides", "template", "warnings", "review": {score, findings, needs_data}, ...}
  {"status": "fix", "errors": ["Slide 3 (two_content).left: ... Fix ..."]}   -> fix ALL, resend the FULL plan
"""

from __future__ import annotations

import argparse
import json
import re
import time
from pathlib import Path

from _common import emit, load_json, require

require({"matplotlib": "matplotlib"})

from pptx_core import paths  # noqa: E402
from pptx_core.images import ImageResolver  # noqa: E402
from pptx_core.library import Library, TemplateError  # noqa: E402
from pptx_core.quality import review  # noqa: E402
from pptx_core.renderer import render_deck  # noqa: E402
from pptx_core.validator import validate_plan  # noqa: E402

MAX_SLIDES = 60


def default_name(title: str) -> str:
    slug = re.sub(r"[^A-Za-z0-9]+", "-", title).strip("-")[:60] or "presentation"
    return f"{slug}.pptx"


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("plan", help="plan JSON file or - for stdin")
    ap.add_argument("--out", "-o", help="output .pptx path (default: output folder / <title>.pptx)")
    ap.add_argument("--preview", action="store_true", help="also render PNG previews + contact sheet")
    args = ap.parse_args()

    try:
        plan = load_json(args.plan)
    except (OSError, ValueError) as exc:
        emit({"status": "fix", "errors": [f"Deck.plan: cannot read JSON ({exc}). Send valid JSON."]})
        raise SystemExit(1) from None
    base_dir = Path(args.plan).resolve().parent if args.plan != "-" else None

    lib = Library()
    try:
        result = validate_plan(plan, lib, ImageResolver(base_dir), max_slides=MAX_SLIDES)
    except TemplateError as exc:
        emit({"status": "error", "error": f"template cannot be loaded: {exc}"})
        raise SystemExit(1) from None
    if not result.ok:
        emit({"status": "fix", "errors": result.errors, "warnings": result.warnings})
        raise SystemExit(1)

    entry = result.entry
    stored = {**plan, "template": entry.id}
    t0 = time.time()
    data, stats = render_deck(entry, result, plan=stored)
    out = Path(args.out) if args.out else paths.output_dir() / default_name(result.title)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(data)
    plans = paths.work_dir() / "plans"
    plans.mkdir(exist_ok=True)
    plan_copy = plans / (out.stem + ".plan.json")
    plan_copy.write_text(json.dumps(stored, indent=1, ensure_ascii=False), encoding="utf-8")

    res = {
        "status": "ok",
        "file": str(out),
        "plan_copy": str(plan_copy),
        "title": result.title,
        "template": entry.id,
        "slides": len(result.slides),
        "render_seconds": round(time.time() - t0, 2),
        "stats": stats.__dict__,
        "warnings": result.warnings,
        "review": review(result),
    }
    if args.preview:
        from pptx_core.preview import PreviewError, render_preview

        try:
            res["preview"] = render_preview(out, paths.work_dir() / "preview" / out.stem)
        except PreviewError as exc:
            res["preview"] = {"error": str(exc)}
    emit(res)


if __name__ == "__main__":
    main()
