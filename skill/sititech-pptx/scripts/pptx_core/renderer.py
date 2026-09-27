"""Render a validated slide plan into .pptx bytes."""

from __future__ import annotations

import io
from dataclasses import dataclass
from typing import Any

from pptx import Presentation
from pptx.util import Emu, Pt

from . import charts_image, charts_native, components, images, tables
from .catalog_gen import all_layouts, body_font_pt
from .models import IMAGE_CHART_TYPES
from .plan_store import embed_plan
from .validator import PlannedSlide, ValidationResult, bullet_level

AUTHOR = "Sititech PowerPoint Skill"
LINE_HEIGHT = Emu(320040)  # 0.35 in for 10 pt source/caption lines
SOURCE_FIELDS = ("source", "footnote")


@dataclass
class RenderStats:
    charts_native: int = 0
    charts_image: int = 0
    tables: int = 0
    images: int = 0
    components: int = 0


def fill_text(ph: Any, kind: str, value: Any) -> None:
    """Write text or bullets into a placeholder without overriding fonts."""
    tf = ph.text_frame
    if kind == "text":
        items = [(line, 0) for line in value.split("\n")]
    else:
        items = [(str(item).strip(), bullet_level(str(item))) for item in value]
    for i, (text, level) in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = text
        if level:
            p.level = min(level, 8)


def add_text_line(slide: Any, left: int, top: int, width: int, text: str, color: str | None = None) -> Any:
    """Small 10 pt line (source or caption) in the template's body font."""
    box = slide.shapes.add_textbox(left, top, width, LINE_HEIGHT)
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = text
    run.font.size = Pt(10)
    if color:
        from pptx.dml.color import RGBColor

        run.font.color.rgb = RGBColor.from_string(color.lstrip("#"))
    return box


def _bounds(ph: Any, slide_size: tuple[int, int]) -> tuple[int, int, int, int]:
    w, h = slide_size
    left = ph.left if ph.left is not None else int(w * 0.05)
    top = ph.top if ph.top is not None else int(h * 0.2)
    width = ph.width if ph.width else int(w * 0.9)
    height = ph.height if ph.height else int(h * 0.7)
    return int(left), int(top), int(width), int(height)


def _remove(shape: Any) -> None:
    el = shape._element
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def _is_empty_text(kind: str, value: Any) -> bool:
    if kind == "text":
        return not value.strip()
    if kind == "bullets":
        return not any(str(v).strip() for v in value)
    return False


def render_deck(
    entry: Any,
    result: ValidationResult,
    rendered_charts_enabled: bool = True,
    plan: dict[str, Any] | None = None,
) -> tuple[bytes, RenderStats]:
    """Build the deck from a successful validation result. Returns (pptx bytes, stats)."""
    prs = Presentation(io.BytesIO(entry.pptx_bytes))
    style_id = tables.default_table_style(prs)
    layouts = all_layouts(prs)
    stats = RenderStats()
    for planned in result.slides:
        render_slide(prs, layouts, entry, planned, style_id, stats)
    prs.core_properties.title = result.title
    prs.core_properties.author = AUTHOR
    prs.core_properties.last_modified_by = AUTHOR
    if plan is not None:
        embed_plan(prs, plan)
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue(), stats


def render_slide(
    prs: Any,
    layouts: list[Any],
    entry: Any,
    planned: PlannedSlide,
    style_id: str | None,
    stats: RenderStats,
) -> Any:
    """Add one slide for ``planned`` at the end of ``prs`` and return it."""
    spec = planned.layout
    slide = prs.slides.add_slide(layouts[spec.layout_index])
    phs = {ph.placeholder_format.idx: ph for ph in slide.placeholders}
    used: set[int] = set()
    text_color = entry.text_colors.get(spec.layout_index, "#404040")
    dark = bool(spec.dark if spec.dark is not None else entry.dark.get(spec.layout_index, False))
    slide_size = (int(prs.slide_width), int(prs.slide_height))

    free_source = next(
        (f for f in SOURCE_FIELDS if f in spec.placeholders and f not in planned.fields),
        None,
    )
    free_caption = "caption" if "caption" in spec.placeholders and "caption" not in planned.fields else None
    source_texts: list[str] = []
    caption_texts: list[str] = []

    # text first so that source/caption fields filled explicitly win
    ordered = sorted(planned.fields.values(), key=lambda fv: fv.kind not in ("text", "bullets"))
    for fv in ordered:
        synthetic = fv.spec.idx < 0 and fv.spec.area
        ph = phs.get(fv.spec.idx)
        if ph is None and not synthetic:
            continue
        if fv.kind in ("text", "bullets"):
            if _is_empty_text(fv.kind, fv.value):
                continue
            if synthetic:
                box = slide.shapes.add_textbox(*fv.spec.area)
                box.text_frame.word_wrap = True
                fill_text(box, fv.kind, fv.value)
                size = Pt(body_font_pt(layouts[spec.layout_index]))
                for para in box.text_frame.paragraphs:
                    for run in para.runs:
                        run.font.size = size if para.level == 0 else Pt(size.pt * 0.85)
                    para.space_after = Pt(6)
                if fv.kind == "bullets":
                    _bulletize(box)
            else:
                fill_text(ph, fv.kind, fv.value)
                used.add(fv.spec.idx)
            continue

        value = fv.value
        note = getattr(value, "caption", None) if fv.kind == "image" else getattr(value, "source", None)
        is_caption = fv.kind == "image"
        target_free = free_caption if is_caption else free_source
        orig = bounds = tuple(fv.spec.area) if synthetic else _bounds(ph, slide_size)
        line_below = bool(note) and target_free is None
        if line_below:
            left, top, width, height = bounds
            bounds = (left, top, width, max(int(height - LINE_HEIGHT), int(height * 0.5)))

        if fv.kind == "chart":
            if value.type in IMAGE_CHART_TYPES:
                png = charts_image.render_chart(
                    value, bounds[2], bounds[3], entry.palette, entry.font, text_color=text_color
                )
                images.add_picture_at(slide, ph, io.BytesIO(png), bounds)
                stats.charts_image += 1
            else:
                charts_native.add_chart(slide, ph, value, entry.palette, bounds)
                stats.charts_native += 1
        elif fv.kind == "table":
            tables.add_table(slide, ph, value, entry.palette, bounds, style_id)
            stats.tables += 1
        elif fv.kind == "kpis":
            components.add_kpi_cards(slide, value, bounds, entry.palette, text_color, dark)
            images._remove(ph)
            stats.components += 1
        elif fv.kind == "steps":
            components.add_steps(slide, value, bounds, entry.palette, text_color, dark)
            images._remove(ph)
            stats.components += 1
        else:
            path = entry.assets[value.image].path if fv.is_asset else fv.path
            if path is None:
                raise FileNotFoundError(value.image)
            fit = value.fit or ("cover" if fv.is_asset and fv.spec.type == "picture" else "contain")
            images.place_image(slide, ph, path, fit, bounds)
            stats.images += 1
        if not synthetic:
            used.add(fv.spec.idx)

        if note:
            if line_below:
                add_text_line(slide, orig[0], orig[1] + orig[3] - int(LINE_HEIGHT), orig[2], note, text_color)
            else:
                (caption_texts if is_caption else source_texts).append(note)

    for fname, texts in ((free_source, source_texts), (free_caption, caption_texts)):
        if fname and texts:
            idx = spec.placeholders[fname].idx
            ph = phs.get(idx)
            if ph is not None:
                fill_text(ph, "text", "; ".join(texts))
                used.add(idx)

    for ph in list(slide.placeholders):
        if ph.placeholder_format.idx not in used:
            _remove(ph)

    if planned.notes:
        slide.notes_slide.notes_text_frame.text = planned.notes
    return slide


def _bulletize(box: Any) -> None:
    """Give a plain text box real bullets (used for synthetic free-area fields)."""
    from lxml import etree
    from pptx.oxml.ns import qn

    for p in box.text_frame.paragraphs:
        ppr = p._p.get_or_add_pPr()
        lvl = int(ppr.get("lvl", "0"))
        ppr.set("marL", str(228600 * (lvl + 1)))
        ppr.set("indent", "-228600")
        for tag in ("a:buNone", "a:buChar", "a:buAutoNum"):
            old = ppr.find(qn(tag))
            if old is not None:
                ppr.remove(old)
        bu = etree.SubElement(ppr, qn("a:buChar"))
        bu.set("char", "\u2022" if lvl == 0 else "\u2013")
