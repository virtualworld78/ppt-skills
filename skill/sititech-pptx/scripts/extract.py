#!/usr/bin/env python3
"""Extract text from an attachment (PDF, DOCX, XLSX, PPTX, CSV, HTML, EML, ZIP, legacy .doc/.xls/.ppt ...).

Usage:
  python extract.py /mnt/user-data/uploads/report.pdf [--max-chars 60000]

Images are not converted to text: the output reports their size; use the file path directly in a plan.
For spreadsheets you want to chart, prefer excel_to_charts.py (structured data + chart suggestions).
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from _common import emit
from pptx_core.extract import ExtractError, extract


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file")
    ap.add_argument("--max-chars", type=int, default=60000)
    ap.add_argument("--json", action="store_true", help="wrap output in JSON")
    args = ap.parse_args()
    path = Path(args.file)
    try:
        kind, payload, meta = extract(path)
    except ExtractError as exc:
        emit({"status": "error", "file": str(path), "error": str(exc)})
        raise SystemExit(1) from None
    except FileNotFoundError:
        emit({"status": "error", "file": str(path), "error": "file not found"})
        raise SystemExit(1) from None
    if kind == "image":
        emit({"status": "ok", "file": str(path), "kind": "image", **meta,
              "use": f'{{"image": "{path}", "fit": "contain", "caption": "..."}}'})  # fmt: skip
        return
    text = payload
    truncated = len(text) > args.max_chars
    if truncated:
        text = text[: args.max_chars] + f"\n[... truncated, {len(payload) - args.max_chars} more chars]"
    if args.json:
        emit({"status": "ok", "file": str(path), "kind": "text", **meta, "chars": len(payload), "text": text})
    else:
        sys.stdout.reconfigure(encoding="utf-8")
        print(f"=== {path.name} ({meta.get('format')}, {len(payload)} chars{', truncated' if truncated else ''}) ===")
        print(text)


if __name__ == "__main__":
    main()
