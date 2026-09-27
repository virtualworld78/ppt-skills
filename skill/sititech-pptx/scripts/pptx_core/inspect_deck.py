"""Dump any .pptx/.potx into JSON: slides, shapes (with addressable ids), text, charts, tables, notes, layouts."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu

from .catalog_gen import all_layouts, compact_catalog, generate_catalog, layout_dark_flags
from .library import open_presentation_bytes
from .models import Catalog
from .plan_store import read_plan

EMU_IN = 914400


def _inches(v: Any) -> float | None:
    return None if v is None else round(int(v) / EMU_IN, 2)


def shape_kind(shape: Any) -> str:
    if shape.is_placeholder:
        return "placeholder"
    if getattr(shape, "has_chart", False) and shape.has_chart:
        return "chart"
    if getattr(shape, "has_table", False) and shape.has_table:
        return "table"
    try:
        st = shape.shape_type
    except NotImplementedError:
        st = None
    if st == MSO_SHAPE_TYPE.PICTURE:
        return "picture"
    if st == MSO_SHAPE_TYPE.GROUP:
        return "group"
    if st == MSO_SHAPE_TYPE.TEXT_BOX:
        return "textbox"
    if shape._element.tag.endswith("}graphicFrame"):
        return "graphic_frame"  # SmartArt, OLE, ...
    if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
        return "shape"
    return str(st).split(".")[-1].split(" ")[0].lower() if st else "other"


def _paragraphs(tf: Any) -> list[str]:
    return [("  " * p.level) + "".join(r.text for r in p.runs) for p in tf.paragraphs]


def chart_data(chart: Any) -> dict[str, Any]:
    out: dict[str, Any] = {"chart_type": str(chart.chart_type).split(" ")[0].split(".")[-1]}
    try:
        plot = chart.plots[0]
        out["categories"] = [str(c) for c in plot.categories]
        out["series"] = {s.name: list(s.values) for p in chart.plots for s in p.series}
    except Exception:
        pass
    if chart.has_title and chart.chart_title.has_text_frame:
        out["title"] = chart.chart_title.text_frame.text
    return out


def describe_shape(shape: Any, include_text: bool = True) -> dict[str, Any]:
    d: dict[str, Any] = {
        "id": shape.shape_id,
        "name": shape.name,
        "kind": shape_kind(shape),
        "box_in": [_inches(shape.left), _inches(shape.top), _inches(shape.width), _inches(shape.height)],
    }
    if shape.is_placeholder:
        pf = shape.placeholder_format
        d["placeholder"] = {"idx": pf.idx, "type": str(pf.type).split(" ")[0].split(".")[-1]}
        if getattr(shape, "has_chart", False) and shape.has_chart:
            d["kind"] = "chart"
        elif getattr(shape, "has_table", False) and shape.has_table:
            d["kind"] = "table"
        elif shape.shape_type == MSO_SHAPE_TYPE.PLACEHOLDER and hasattr(shape, "image"):
            d["kind"] = "picture"
    if include_text and getattr(shape, "has_text_frame", False) and shape.has_text_frame:
        paras = _paragraphs(shape.text_frame)
        if any(p.strip() for p in paras):
            d["text"] = paras if len(paras) > 1 else paras[0]
    if d["kind"] == "chart":
        d["chart"] = chart_data(shape.chart)
    if d["kind"] == "table":
        d["table"] = [[c.text for c in r.cells] for r in shape.table.rows]
    if d["kind"] == "group":
        d["children"] = [describe_shape(s, include_text) for s in shape.shapes]
    return d


def inspect(path: Path, include_layouts: bool = True, max_slides: int = 200) -> dict[str, Any]:
    prs, _ = open_presentation_bytes(path.read_bytes(), path.name)
    layouts = all_layouts(prs)
    index_of = {id(lay._element): i for i, lay in enumerate(layouts)}
    slides = []
    free_text_shapes = placeholder_text_shapes = 0
    for n, slide in enumerate(prs.slides, 1):
        if n > max_slides:
            break
        shapes = [describe_shape(s) for s in slide.shapes]
        for s in shapes:
            if "text" in s:
                if s["kind"] == "placeholder":
                    placeholder_text_shapes += 1
                else:
                    free_text_shapes += 1
            if s["kind"] == "group":
                free_text_shapes += sum(1 for c in s.get("children", []) if "text" in c)
        entry: dict[str, Any] = {
            "number": n,
            "layout": slide.slide_layout.name,
            "layout_index": index_of.get(id(slide.slide_layout._element)),
            "shapes": shapes,
        }
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            entry["notes"] = slide.notes_slide.notes_text_frame.text
        slides.append(entry)
    out: dict[str, Any] = {
        "file": str(path),
        "slide_size_in": [_inches(prs.slide_width), _inches(prs.slide_height)],
        "aspect": "16:9" if abs(int(prs.slide_width) / int(prs.slide_height) - 16 / 9) < 0.02 else "other",
        "masters": len(prs.slide_masters),
        "layouts_count": len(layouts),
        "slides_count": len(prs.slides),
        "has_embedded_plan": read_plan(prs) is not None,
        "slides": slides,
    }
    cat = Catalog.model_validate(generate_catalog(prs, path.stem, path.stem))
    deck_layouts = compact_catalog(cat, {}, [], {})["layouts"]
    if include_layouts:
        out["deck_layouts"] = deck_layouts
    out["design_hint"] = design_hint(len(prs.slides), free_text_shapes, placeholder_text_shapes, deck_layouts)
    out["_free_text"], out["_ph_text"] = free_text_shapes, placeholder_text_shapes
    out["dark_layouts"] = [layouts[i].name for i, d in layout_dark_flags(prs).items() if d]
    return out


def design_hint(n_slides: int, free_text: int, ph_text: int, layouts: dict[str, Any]) -> dict[str, Any]:
    """Recommend 'layout' mode (fill template layouts) or 'prototype' mode (clone designed sample slides)."""
    rich_layouts = [k for k, v in layouts.items() if len(v.get("fields", {})) >= 2]
    reasons = []
    mode = "layout"
    if n_slides and free_text > ph_text:
        mode = "prototype"
        reasons.append(
            f"sample slides carry most text in free text boxes ({free_text} vs {ph_text} in placeholders): "
            "the design lives in the slides, not in the layouts"
        )
    if len(rich_layouts) < 3:
        if n_slides:
            mode = "prototype"
        reasons.append(f"only {len(rich_layouts)} layouts with 2+ fillable fields")
    if mode == "layout":
        reasons.append(f"{len(rich_layouts)} usable layouts with placeholders")
    return {"recommended_mode": mode, "reasons": reasons}


def emu(v: float) -> int:
    return int(Emu(int(v * EMU_IN)))
