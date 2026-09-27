#!/usr/bin/env python3
"""Render slide PNGs and a contact sheet for visual QA (LibreOffice -> PDF -> PNG).

Usage:
  python preview.py deck.pptx [--slides 1,3,5] [--out DIR] [--width 960]

Then LOOK at contact-sheet.png (whole deck) and individual slide-N.png files.
"""

from __future__ import annotations

import argparse
from pathlib import Path

from _common import emit, require

require()

from pptx_core import paths  # noqa: E402
from pptx_core.preview import PreviewError, render_preview  # noqa: E402


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck")
    ap.add_argument("--slides", help="comma-separated 1-based slide numbers (default: all)")
    ap.add_argument("--out", help="output folder (default: workspace/preview/<deck>)")
    ap.add_argument("--width", type=int, default=960)
    args = ap.parse_args()
    deck = Path(args.deck)
    if not deck.is_file():
        emit({"status": "error", "error": f"file not found: {deck}"})
        raise SystemExit(1)
    pages = [int(x) for x in args.slides.split(",")] if args.slides else None
    out = Path(args.out) if args.out else paths.work_dir() / "preview" / deck.stem
    try:
        res = render_preview(deck, out, pages, args.width)
    except PreviewError as exc:
        emit({"status": "error", "error": str(exc)})
        raise SystemExit(1) from None
    emit({"status": "ok", **res})


if __name__ == "__main__":
    main()
