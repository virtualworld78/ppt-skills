#!/usr/bin/env python3
"""Describe an existing deck or template: slides, addressable shapes (id/name), text, charts, tables, notes,
its own layouts (usable with edit_deck.py add_slide) and a layout-vs-prototype design hint.

Usage:
  python inspect_deck.py deck.pptx [--no-layouts] [--no-text] [--plan-out plan.json]

If the deck was built by this skill it contains its plan: --plan-out writes it so you can edit and rebuild.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from _common import emit, require

require()

from pptx_core.inspect_deck import inspect  # noqa: E402
from pptx_core.library import TemplateError  # noqa: E402
from pptx_core.plan_store import read_plan_from_file  # noqa: E402


def _strip_text(node: dict) -> None:
    node.pop("text", None)
    for c in node.get("children", []):
        _strip_text(c)


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck")
    ap.add_argument("--no-layouts", action="store_true")
    ap.add_argument("--no-text", action="store_true", help="structure only (smaller output)")
    ap.add_argument("--plan-out", help="write the embedded plan (if any) to this JSON file")
    args = ap.parse_args()
    path = Path(args.deck)
    try:
        res = inspect(path, include_layouts=not args.no_layouts)
    except (TemplateError, FileNotFoundError) as exc:
        emit({"status": "error", "error": str(exc)})
        raise SystemExit(1) from None
    res.pop("_free_text", None)
    res.pop("_ph_text", None)
    if args.no_text:
        for s in res["slides"]:
            for sh in s["shapes"]:
                _strip_text(sh)
    if args.plan_out:
        plan = read_plan_from_file(path)
        if plan is None:
            res["plan_out"] = "no embedded plan (deck not built by this skill, or edited afterwards)"
        else:
            Path(args.plan_out).write_text(json.dumps(plan, indent=1, ensure_ascii=False), encoding="utf-8")
            res["plan_out"] = args.plan_out
    emit({"status": "ok", **res})


if __name__ == "__main__":
    main()
