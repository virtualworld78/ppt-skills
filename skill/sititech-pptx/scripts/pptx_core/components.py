"""Native-shape visual components in theme colors: KPI cards and process steps (chevron / timeline).

All text inherits the template's theme fonts; only sizes and colors are set so the result stays on brand.
"""

from __future__ import annotations

from typing import Any

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Pt

from .catalog_gen import luminance
from .models import KpiCards, Steps

GOOD = "#2E7D32"
BAD = "#C62828"
NEUTRAL = "#6B7280"
ARROWS = {"up": "\u25b2", "down": "\u25bc", "flat": "\u25b6"}


def _rgb(hex_color: str) -> RGBColor:
    return RGBColor.from_string(hex_color.lstrip("#").upper())


def mix(hex_a: str, hex_b: str, t: float) -> str:
    """Linear blend of two ``#RRGGBB`` colors (t=0 -> a, t=1 -> b)."""
    a = [int(hex_a.lstrip("#")[i : i + 2], 16) for i in (0, 2, 4)]
    b = [int(hex_b.lstrip("#")[i : i + 2], 16) for i in (0, 2, 4)]
    return "#" + "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(a, b, strict=True))


def _dark_light(palette: list[str]) -> tuple[str, str]:
    """(darker, brighter) of the first two palette colors."""
    a, b = palette[0], palette[1] if len(palette) > 1 else palette[0]
    return (a, b) if luminance(a) <= luminance(b) else (b, a)


def _text(
    shape: Any,
    lines: list[tuple[str, float, bool, str]],
    align: Any = PP_ALIGN.CENTER,
    anchor: Any = MSO_ANCHOR.MIDDLE,
    margin: int = 91440,
) -> None:
    """Write ``(text, size_pt, bold, hex_color)`` lines into a shape's text frame."""
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = margin
    tf.margin_top = tf.margin_bottom = margin // 2
    first = True
    for text, size, bold, color in lines:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = _rgb(color)


def _alpha(shape: Any, percent: int) -> None:
    """Set the solid fill opacity (0-100)."""
    from lxml import etree
    from pptx.oxml.ns import qn

    clr = shape._element.spPr.find(f"{qn('a:solidFill')}/{qn('a:srgbClr')}")
    if clr is not None:
        etree.SubElement(clr, qn("a:alpha")).set("val", str(percent * 1000))


def _no_line(shape: Any) -> None:
    shape.line.fill.background()


def _shadowless(shape: Any) -> None:
    """Remove the theme's default shape effects (shadow) for a flat, modern look."""
    from lxml import etree
    from pptx.oxml.ns import qn

    sppr = shape._element.spPr
    if sppr.find(qn("a:effectLst")) is None:
        effect = etree.SubElement(sppr, qn("a:effectLst"))
        # schema order: ... ln, effectLst, scene3d, sp3d, extLst
        for tag in ("a:scene3d", "a:sp3d", "a:extLst"):
            later = sppr.find(qn(tag))
            if later is not None:
                later.addprevious(effect)
                break


def add_kpi_cards(
    slide: Any,
    comp: KpiCards,
    bounds: tuple[int, int, int, int],
    palette: list[str],
    text_color: str,
    dark: bool,
) -> list[Any]:
    """Row of KPI cards: big value, label, optional delta with a trend arrow."""
    left, top, width, height = bounds
    n = len(comp.kpis)
    gap = int(width * 0.03)
    card_w = (width - gap * (n - 1)) // n
    card_h = min(height, int(card_w * 0.85), int(Emu(914400 * 2.6)))
    y = top + (height - card_h) // 2
    deep, bright = _dark_light(palette)
    value_pt = max(22, min(48, card_h / 12700 * 0.28))
    label_pt = max(13, min(18, value_pt * 0.42))
    shapes = []
    for i, k in enumerate(comp.kpis):
        x = left + i * (card_w + gap)
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, card_w, card_h)
        card.adjustments[0] = 0.06
        card.fill.solid()
        if dark:
            card.fill.fore_color.rgb = _rgb("#FFFFFF")
            _alpha(card, 10)  # translucent white works on any dark background
            value_color, label_color = bright, text_color
        else:
            card.fill.fore_color.rgb = _rgb(mix(bright, "#FFFFFF", 0.9))
            value_color, label_color = deep, text_color
        _no_line(card)
        _shadowless(card)
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x + int(card_w * 0.08), y, int(card_w * 0.84), Emu(45720))
        bar.fill.solid()
        bar.fill.fore_color.rgb = _rgb(bright)
        _no_line(bar)
        _shadowless(bar)
        lines = [(k.value, value_pt, True, value_color), (k.label, label_pt, False, label_color)]
        if k.delta:
            trend = k.trend or (
                "up"
                if k.delta.strip().startswith("+")
                else "down"
                if k.delta.strip().startswith(("-", "\u2212"))
                else "flat"
            )
            good = trend == k.good
            color = NEUTRAL if trend == "flat" else (GOOD if good else BAD)
            if dark and trend != "flat":
                color = mix(color, "#FFFFFF", 0.35)
            lines.append((f"{ARROWS[trend]} {k.delta}", label_pt * 0.9, True, color))
        _text(card, lines)
        shapes.append(card)
    return shapes


def add_steps(
    slide: Any,
    comp: Steps,
    bounds: tuple[int, int, int, int],
    palette: list[str],
    text_color: str,
    dark: bool,
) -> list[Any]:
    """Process chevrons or a milestone timeline with descriptions underneath."""
    if comp.style == "timeline":
        return _timeline(slide, comp, bounds, palette, text_color, dark)
    left, top, width, height = bounds
    n = len(comp.steps)
    overlap = int(width * 0.012)
    step_w = (width + overlap * (n - 1)) // n
    chev_h = min(int(height * 0.3), Emu(914400 * 0.95))
    has_text = any(s.text for s in comp.steps)
    desc_h = int(chev_h * 1.6) if has_text else 0
    block_h = chev_h + int(chev_h * 0.25) + desc_h
    y = top + max(0, (height - block_h) // 2)
    deep, bright = _dark_light(palette)
    title_pt = max(12, min(18, chev_h / 12700 * 0.24))
    desc_pt = 14 if n <= 4 else 12
    shapes = []
    for i, st in enumerate(comp.steps):
        x = left + i * (step_w - overlap)
        kind = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
        shp = slide.shapes.add_shape(kind, x, y, step_w, chev_h)
        fill = mix(deep, bright, i / max(1, n - 1))
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(fill)
        _no_line(shp)
        _shadowless(shp)
        _text(
            shp,
            [(st.title, title_pt, True, "#FFFFFF" if luminance(fill) < 0.62 else "#1F2937")],
            margin=int(chev_h * 0.35),
        )
        shapes.append(shp)
        if st.text:
            box = slide.shapes.add_textbox(
                x + int(step_w * 0.1), y + chev_h + int(chev_h * 0.25), int(step_w * 0.78), desc_h
            )
            _text(box, [(st.text, desc_pt, False, text_color)], align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, margin=0)
    return shapes


def _timeline(
    slide: Any, comp: Steps, bounds: tuple[int, int, int, int], palette: list[str], text_color: str, dark: bool
) -> list[Any]:
    left, top, width, height = bounds
    n = len(comp.steps)
    seg = width // n
    dot = min(Emu(int(914400 * 0.5)), int(seg * 0.25))
    line_y = top + int(height * 0.4)
    deep, bright = _dark_light(palette)
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, left + seg // 2, line_y, left + width - seg // 2, line_y)
    line.line.color.rgb = _rgb(mix(bright, "#FFFFFF", 0.35) if not dark else mix(bright, "#000000", 0.2))
    line.line.width = Pt(2.5)
    shapes = [line]
    for i, st in enumerate(comp.steps):
        cx = left + seg * i + seg // 2
        circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, cx - dot // 2, line_y - dot // 2, dot, dot)
        circle.fill.solid()
        circle.fill.fore_color.rgb = _rgb(deep if i < n - 1 else bright)
        circle.line.color.rgb = _rgb("#FFFFFF")
        circle.line.width = Pt(2)
        _shadowless(circle)
        _text(circle, [(str(i + 1), max(10, dot / 12700 * 0.36), True, "#FFFFFF")], margin=0)
        box = slide.shapes.add_textbox(
            cx - int(seg * 0.46), line_y + int(dot * 0.9), int(seg * 0.92), int(height * 0.55)
        )
        lines = [(st.title, 18 if n <= 5 else 15, True, deep if not dark else "#FFFFFF")]
        if st.text:
            lines.append((st.text, 14 if n <= 5 else 12, False, text_color))
        _text(box, lines, anchor=MSO_ANCHOR.TOP, margin=0)
        shapes.extend([circle, box])
    return shapes
