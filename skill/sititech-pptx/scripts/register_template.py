#!/usr/bin/env python3
"""Register a customer template (.pptx/.potx/.pptm/.potm, or a sample deck) so build_deck.py can use it.

Usage:
  python register_template.py /mnt/user-data/uploads/Acme_Template.potx [--id acme] [--default] [--gallery]

What it does:
  1. Copies the file into the workspace as templates/<id>/master.pptx (macros dropped, .potx converted).
  2. Generates a catalog from ALL slide masters/layouts: field names, types, char/bullet limits, dark flags,
     free areas under titles, theme palette + fonts. Written to templates/<id>/catalog.generated.json.
     To curate (rename layouts, better use_when, adjust limits, add rules) save an edited copy as
     templates/<id>/catalog.json in the same folder - it then takes precedence.
  3. Inspects any sample slides and recommends 'layout' mode (fill layouts with build_deck.py) or
     'prototype' mode (duplicate + re-text designed sample slides with edit_deck.py).
  4. --gallery renders one sample slide per layout (+ PNG previews) so you can SEE the template.
"""

from __future__ import annotations

import argparse
import shutil
from pathlib import Path

from _common import emit, require

require({"matplotlib": "matplotlib"})

from pptx_core import paths  # noqa: E402
from pptx_core.catalog_gen import compact_catalog, slugify  # noqa: E402
from pptx_core.images import ImageResolver  # noqa: E402
from pptx_core.inspect_deck import design_hint, inspect  # noqa: E402
from pptx_core.library import Library, TemplateError, open_presentation_bytes  # noqa: E402
from pptx_core.renderer import render_deck  # noqa: E402
from pptx_core.validator import validate_plan  # noqa: E402


def _sample_value(name: str, spec: object, img: Path, palette: list[str]) -> object:
    ftype = spec.type
    limit = spec.max_chars or 60
    if ftype == "picture":
        return {"image": str(img), "fit": "cover"}
    if ftype == "chart":
        return {"type": "column", "categories": ["Q1", "Q2", "Q3", "Q4"], "series": {"Sample": [3, 4, 4.5, 5.2]}}
    if ftype == "table":
        return {"columns": ["Item", "Value"], "rows": [["Alpha", "1.2"], ["Beta", "3.4"]]}
    if name in ("title", "subtitle") or ftype == "text":
        label = f"{name} ({limit} chars)" if limit >= 16 else name[:limit]
        return label[:limit]
    return [f"{name}: text, bullets, chart, table, image, kpis or steps"[: max(10, limit - 2)]]


def build_gallery(entry_id: str, lib: Library, out: Path) -> dict:
    from PIL import Image, ImageDraw

    entry = lib.get(entry_id)
    img = paths.work_dir() / "gallery-picture.png"
    im = Image.new("RGB", (1600, 900), "#9CA3AF")
    ImageDraw.Draw(im).text((60, 60), "picture area", fill="#FFFFFF")
    im.save(img)
    slides = []
    for lid, spec in entry.enabled_layouts().items():
        content = {name: _sample_value(name, ph, img, entry.palette) for name, ph in spec.placeholders.items()}
        slides.append({"layout": lid, "content": content, "notes": f"layout id: {lid}"})
    plan = {"title": f"{entry.display_name} layout gallery", "template": entry_id, "slides": slides}
    res = validate_plan(plan, lib, ImageResolver(), max_slides=200)
    if not res.ok:
        # drop failing slides and retry once so the gallery still shows most layouts
        bad = {int(e.split()[1]) for e in res.errors if e.startswith("Slide ")}
        plan["slides"] = [s for i, s in enumerate(slides, 1) if i not in bad]
        res = validate_plan(plan, lib, ImageResolver(), max_slides=200)
        if not res.ok:
            return {"error": "; ".join(res.errors[:5])}
    data, _ = render_deck(entry, res)
    out.write_bytes(data)
    info: dict = {"file": str(out), "slides": len(res.slides)}
    try:
        from pptx_core.preview import render_preview

        info["preview"] = render_preview(out, paths.work_dir() / "preview" / out.stem)
    except Exception as exc:  # previews are optional
        info["preview"] = {"error": str(exc)}
    return info


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file")
    ap.add_argument("--id", help="template id (default: from file name)")
    ap.add_argument("--default", action="store_true", help="make it the default template for this session")
    ap.add_argument("--gallery", action="store_true", help="render a layout gallery deck + previews")
    args = ap.parse_args()
    src = Path(args.file)
    if not src.is_file():
        emit({"status": "error", "error": f"file not found: {src}"})
        raise SystemExit(1)
    if src.suffix.lower() == ".ppt":
        from pptx_core.extract import ExtractError, office_convert

        try:
            src = office_convert(src)
        except ExtractError as exc:
            emit({"status": "error", "error": str(exc)})
            raise SystemExit(1) from None
    tid = slugify(args.id or src.stem, "-")
    try:
        _, pptx_bytes = open_presentation_bytes(src.read_bytes(), src.name)
    except TemplateError as exc:
        emit({"status": "error", "error": str(exc)})
        raise SystemExit(1) from None

    folder = paths.user_templates_dir() / tid
    if folder.exists():
        keep = folder / "catalog.json"
        curated = keep.read_text(encoding="utf-8") if keep.exists() else None
        shutil.rmtree(folder)
        folder.mkdir(parents=True)
        if curated:
            keep.write_text(curated, encoding="utf-8")
    else:
        folder.mkdir(parents=True)
    (folder / "master.pptx").write_bytes(pptx_bytes)
    original = folder / "original.pptx"
    original.write_bytes(pptx_bytes)
    if args.default:
        paths.save_state(default_template=tid)

    lib = Library()
    try:
        entry = lib.get(tid)
    except TemplateError as exc:
        emit({"status": "error", "error": str(exc)})
        raise SystemExit(1) from None
    info = inspect(original, include_layouts=False)
    compact = compact_catalog(entry.catalog, {k: a.description for k, a in entry.assets.items()}, [], {})
    info["design_hint"] = design_hint(info["slides_count"], info["_free_text"], info["_ph_text"], compact["layouts"])
    out = {
        "status": "ok",
        "template": tid,
        "folder": str(folder),
        "catalog_file": str(entry.catalog_path) if entry.catalog_path else None,
        "catalog_source": entry.catalog_source,
        "default": paths.default_template_id() == tid,
        "slide_size_in": info["slide_size_in"],
        "aspect": info["aspect"],
        "masters": info["masters"],
        "layouts_total": info["layouts_count"],
        "layouts_usable": len(compact["layouts"]),
        "palette": entry.palette,
        "font": entry.font,
        "sample_slides": info["slides_count"],
        "design_hint": info["design_hint"],
        "prototype_source": str(original) if info["slides_count"] else None,
        "layouts": compact["layouts"],
        "warnings": entry.warnings,
        "next": f'use "template": "{tid}" in the plan; run catalog.py --template {tid} for formats and rules',
    }
    if args.gallery:
        out["gallery"] = build_gallery(tid, lib, paths.work_dir() / f"{tid}-gallery.pptx")
    emit(out)


if __name__ == "__main__":
    main()
