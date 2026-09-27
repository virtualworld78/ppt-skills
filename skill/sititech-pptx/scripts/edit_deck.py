#!/usr/bin/env python3
"""Apply targeted, format-preserving edits to an existing deck.

Usage:
  python edit_deck.py deck.pptx ops.json --out /mnt/user-data/outputs/deck-v2.pptx

ops.json is a list, applied in order (slide numbers are 1-based and refer to the deck AFTER previous ops):
  {"op": "replace_text", "find": "2025", "replace": "2026", "slides"?: [..], "notes"?: bool, "match_case"?: bool}
  {"op": "set_text", "slide": 3, "shape": "title" | "ph:1" | <id> | "<name>", "text": "..." | "bullets": [..]}
  {"op": "set_notes", "slide": 3, "text": "..."}
  {"op": "delete_slides", "slides": [4, 7]}
  {"op": "move_slide", "slide": 5, "to": 2}
  {"op": "duplicate_slide", "slide": 2, "to"?: 3}
  {"op": "delete_shape", "slide": 2, "shape": 12}
  {"op": "replace_image", "slide": 4, "shape": "Picture 3", "image": "/mnt/user-data/uploads/x.png", "fit"?: "cover"|"contain"}
  {"op": "update_chart", "slide": 5, "shape": "Chart 2", "categories": [..], "series": {"name": [..]}, "number_format"?: "0%"}
  {"op": "update_table", "slide": 6, "shape": "Table 1", "rows": [[..], ..], "start_row"?: 1}
  {"op": "add_slide", "layout": "<deck layout id from inspect_deck.py>", "content": {...}, "notes"?: "...", "position"?: 4}
"""

from __future__ import annotations

import argparse
from pathlib import Path

from _common import emit, load_json, require

require()

from pptx_core import paths  # noqa: E402
from pptx_core.edit import EditError, apply_ops  # noqa: E402
from pptx_core.library import TemplateError  # noqa: E402


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck")
    ap.add_argument("ops", help="ops JSON file or - for stdin")
    ap.add_argument("--out", "-o")
    ap.add_argument("--preview", action="store_true")
    args = ap.parse_args()
    src = Path(args.deck)
    ops = load_json(args.ops)
    if isinstance(ops, dict):
        ops = ops.get("ops", [ops])
    base_dir = Path(args.ops).resolve().parent if args.ops != "-" else None
    try:
        data, log = apply_ops(src, ops, base_dir)
    except (EditError, TemplateError) as exc:
        emit({"status": "fix", "errors": [str(exc)], "note": "nothing was saved; fix the op and resend all ops"})
        raise SystemExit(1) from None
    out = Path(args.out) if args.out else paths.output_dir() / f"{src.stem}-edited.pptx"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(data)
    res = {"status": "ok", "file": str(out), "applied": log}
    if args.preview:
        from pptx_core.preview import PreviewError, render_preview

        try:
            res["preview"] = render_preview(out, paths.work_dir() / "preview" / out.stem)
        except PreviewError as exc:
            res["preview"] = {"error": str(exc)}
    emit(res)


if __name__ == "__main__":
    main()
