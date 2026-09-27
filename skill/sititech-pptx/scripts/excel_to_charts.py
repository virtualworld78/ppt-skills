#!/usr/bin/env python3
"""Analyze an Excel/CSV file: every data block becomes a ready-to-paste chart spec + table spec + key stats,
and every chart already in the workbook is converted to an equivalent native (editable) PowerPoint chart.

Usage:
  python excel_to_charts.py /mnt/user-data/uploads/sales.xlsx [--sheet "Q3"] [--compact]

Paste `suggested_chart` / `excel_charts[].spec` into a content field, then add title-worthy insight from
`stats` (growth, top share, max/min) and a `source` like "Source: sales.xlsx, sheet Q3".
"""

from __future__ import annotations

import argparse
from pathlib import Path

from _common import emit, require

require({"openpyxl": "openpyxl"})

from pptx_core.excel import analyze  # noqa: E402


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file")
    ap.add_argument("--sheet", help="only this sheet")
    ap.add_argument("--compact", action="store_true", help="omit table specs (smaller output)")
    args = ap.parse_args()
    path = Path(args.file)
    if not path.is_file():
        emit({"status": "error", "error": f"file not found: {path}"})
        raise SystemExit(1)
    try:
        res = analyze(path)
    except Exception as exc:
        emit({"status": "error", "error": f"{type(exc).__name__}: {exc}"})
        raise SystemExit(1) from None
    if args.sheet:
        res["sheets"] = [s for s in res["sheets"] if s["name"] == args.sheet]
        res["excel_charts"] = [c for c in res["excel_charts"] if c.get("sheet") == args.sheet]
    if args.compact:
        for s in res["sheets"]:
            for b in s["blocks"]:
                b.pop("table", None)
    res["source_hint"] = f"Source: {path.name}"
    emit({"status": "ok", **res})


if __name__ == "__main__":
    main()
