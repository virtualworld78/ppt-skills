#!/usr/bin/env python3
"""Print the compact catalog (layouts, fields + limits, formats, rules, palette) for a template.

Usage:
  python catalog.py                      # default template
  python catalog.py --template acme      # a bundled or registered template
  python catalog.py --list               # list templates only
"""

from __future__ import annotations

import argparse

from _common import emit, require

require()

from pptx_core import paths  # noqa: E402
from pptx_core.catalog_gen import compact_catalog  # noqa: E402
from pptx_core.library import Library, TemplateError  # noqa: E402


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--template", "-t")
    ap.add_argument("--list", action="store_true")
    args = ap.parse_args()
    lib = Library()
    if args.list:
        emit({"default": lib.default_id(), "templates": lib.available(), "errors": lib.errors})
        return
    try:
        entry = lib.get(args.template)
    except KeyError:
        emit({"status": "error", "error": f"unknown template '{args.template}'", "templates": lib.ids()})
        raise SystemExit(1) from None
    except TemplateError as exc:
        emit({"status": "error", "error": str(exc)})
        raise SystemExit(1) from None
    features = {
        "native_charts": "editable, data embedded as Excel",
        "components": "kpis (KPI cards) and steps (chevron/timeline) in any content field",
        "output_dir": str(paths.output_dir()),
    }
    out = compact_catalog(
        entry.catalog,
        {k: a.description for k, a in entry.assets.items()},
        lib.available(),
        features,
        palette=entry.palette,
    )
    out["default_template"] = lib.default_id()
    out["catalog_source"] = entry.catalog_source
    if entry.catalog_path:
        out["catalog_file"] = str(entry.catalog_path)
    if entry.warnings:
        out["template_warnings"] = entry.warnings
    emit(out)


if __name__ == "__main__":
    main()
