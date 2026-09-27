"""Draft catalog generation from slide layouts (spec §8.3) plus theme palette/font extraction (§8.6)."""

from __future__ import annotations

import math
import re
import unicodedata
from typing import Any

from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.presentation import Presentation as PresentationT
from pptx.util import Emu

EMU_PER_PT = 12700

TITLE_TYPES = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.VERTICAL_TITLE}
EXCLUDED_TYPES = {
    PP_PLACEHOLDER.DATE,
    PP_PLACEHOLDER.FOOTER,
    PP_PLACEHOLDER.SLIDE_NUMBER,
    PP_PLACEHOLDER.HEADER,
}
# PowerPoint placeholder type -> (catalog type, base field name)
TYPE_MAP: dict[Any, tuple[str, str]] = {
    PP_PLACEHOLDER.TITLE: ("text", "title"),
    PP_PLACEHOLDER.CENTER_TITLE: ("text", "title"),
    PP_PLACEHOLDER.VERTICAL_TITLE: ("text", "title"),
    PP_PLACEHOLDER.SUBTITLE: ("text", "subtitle"),
    PP_PLACEHOLDER.BODY: ("text", "body"),
    PP_PLACEHOLDER.VERTICAL_BODY: ("text", "body"),
    PP_PLACEHOLDER.OBJECT: ("content", "content"),
    PP_PLACEHOLDER.VERTICAL_OBJECT: ("content", "content"),
    PP_PLACEHOLDER.PICTURE: ("picture", "picture"),
    PP_PLACEHOLDER.BITMAP: ("picture", "picture"),
    PP_PLACEHOLDER.CHART: ("chart", "chart"),
    PP_PLACEHOLDER.TABLE: ("table", "table"),
}


def slugify(text: str, sep: str = "-") -> str:
    """ASCII slug: lowercase, non-alphanumerics collapsed to ``sep``."""
    norm = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode("ascii").lower()
    slug = re.sub(r"[^a-z0-9]+", sep, norm).strip(sep)
    return slug or "untitled"


def all_layouts(prs: PresentationT) -> list[Any]:
    """Layouts of every slide master, flattened (``layout_index`` refers to this list)."""
    return [layout for master in prs.slide_masters for layout in master.slide_layouts]


def luminance(hex_color: str) -> float:
    """Relative luminance 0..1 of ``#RRGGBB``."""
    h = hex_color.lstrip("#")
    try:
        r, g, b = (int(h[i : i + 2], 16) / 255 for i in (0, 2, 4))
    except ValueError:
        return 0.0
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


# --------------------------------------------------------------------------- theme


def _theme_element(prs: PresentationT) -> Any | None:
    try:
        master = prs.slide_masters[0]
        theme_part = master.part.part_related_by(RT.THEME)
    except (IndexError, KeyError):
        return None
    from lxml import etree

    return etree.fromstring(theme_part.blob)


def theme_palette(prs: PresentationT) -> list[str]:
    """``accent1``..``accent6`` of the first master's theme as ``#RRGGBB``."""
    theme = _theme_element(prs)
    if theme is None:
        return []
    scheme = theme.find(f".//{qn('a:clrScheme')}")
    if scheme is None:
        return []
    out: list[str] = []
    for i in range(1, 7):
        el = scheme.find(qn(f"a:accent{i}"))
        if el is None:
            continue
        srgb = el.find(qn("a:srgbClr"))
        sys_ = el.find(qn("a:sysClr"))
        val = srgb.get("val") if srgb is not None else (sys_.get("lastClr") if sys_ is not None else None)
        if val and re.fullmatch(r"[0-9A-Fa-f]{6}", val):
            out.append("#" + val.upper())
    return out


def theme_minor_font(prs: PresentationT) -> str | None:
    """Theme minor (body) Latin typeface."""
    theme = _theme_element(prs)
    if theme is None:
        return None
    el = theme.find(f".//{qn('a:fontScheme')}/{qn('a:minorFont')}/{qn('a:latin')}")
    face = el.get("typeface") if el is not None else None
    return face or None


def _scheme_colors(prs: PresentationT) -> dict[str, str]:
    theme = _theme_element(prs)
    if theme is None:
        return {}
    scheme = theme.find(f".//{qn('a:clrScheme')}")
    out: dict[str, str] = {}
    if scheme is None:
        return out
    for el in scheme:
        name = el.tag.split("}")[1]
        srgb, sys_ = el.find(qn("a:srgbClr")), el.find(qn("a:sysClr"))
        val = srgb.get("val") if srgb is not None else (sys_.get("lastClr") if sys_ is not None else None)
        if val:
            out[name] = "#" + val.upper()
    return out


def layout_text_colors(prs: PresentationT) -> dict[int, str]:
    """Theme text color (``tx1`` after color mapping) for every layout, used for rendered chart text."""
    colors = _scheme_colors(prs)
    out: dict[int, str] = {}
    for index, layout in enumerate(all_layouts(prs)):
        master_map = layout.slide_master._element.find(qn("p:clrMap"))
        tx1 = master_map.get("tx1", "dk1") if master_map is not None else "dk1"
        ovr = layout._element.find(f"{qn('p:clrMapOvr')}/{qn('a:overrideClrMapping')}")
        if ovr is not None:
            tx1 = ovr.get("tx1", tx1)
        out[index] = colors.get(tx1, "#404040")
    return out


# --------------------------------------------------------------------------- font size


def _sz_in(element: Any) -> float | None:
    if element is None:
        return None
    for path in (
        "./p:txBody/a:lstStyle/a:lvl1pPr/a:defRPr/@sz",
        "./p:txBody/a:p/a:pPr/a:defRPr/@sz",
        "./p:txBody/a:p/a:r/a:rPr/@sz",
        "./p:txBody/a:p/a:endParaRPr/@sz",
    ):
        vals = element.xpath(path)
        if vals:
            return int(vals[0]) / 100.0
    return None


def placeholder_font_pt(layout_ph: Any, layout: Any, is_title: bool) -> float:
    """Font size walk: layout placeholder -> master placeholder -> master text styles -> 28/18."""
    sz = _sz_in(layout_ph._element)
    if sz:
        return sz
    try:
        base = layout_ph._base_placeholder
    except (AttributeError, KeyError):
        base = None
    if base is not None:
        sz = _sz_in(base._element)
        if sz:
            return sz
    master = layout.slide_master
    style = "p:titleStyle" if is_title else "p:bodyStyle"
    vals = master._element.xpath(f"./p:txStyles/{style}/a:lvl1pPr/a:defRPr/@sz")
    if vals:
        return int(vals[0]) / 100.0
    return 28.0 if is_title else 18.0


def estimate_limits(width: int, height: int, font_pt: float) -> tuple[int, int]:
    """(max_chars, max_bullets) per spec §8.3."""
    w_pt, h_pt = width / EMU_PER_PT, height / EMU_PER_PT
    raw = math.floor((w_pt / (font_pt * 0.55)) * (h_pt / (font_pt * 1.25)) * 0.75)
    max_chars = max(10, raw // 10 * 10)
    max_bullets = min(8, max(3, math.floor(h_pt / (font_pt * 1.25 * 1.4))))
    return max_chars, max_bullets


# --------------------------------------------------------------------------- use_when


def use_when_for(name: str, fields: list[dict[str, Any]] | None = None, is_title_layout: bool = False) -> str:
    """Description from the layout name, falling back to the placeholder structure."""
    n = (name or "").lower()
    if "closing" in n or "thank" in n or n.strip() in ("end", "contact"):
        return "Final slide with thanks, next steps and contact details"
    if "agenda" in n or "contents" in n:
        return "Agenda or overview of the deck's topics"
    if "section" in n or "divider" in n or "chapter" in n:
        return "Section divider that introduces a new part of the deck"
    if "comparison" in n or ("two" in n and "content" in n) or "2 content" in n:
        return "Side-by-side comparison of two items: text, chart, table or image in each"
    if any(k in n for k in ("picture", "screenshot", "image", "photo")):
        return "Image or screenshot slide"
    if "chart" in n or "graph" in n:
        return "Slide built around one chart"
    if "table" in n:
        return "Slide built around one data table"
    if "quote" in n or "statement" in n:
        return "A single key statement or quote with attribution"
    if "kpi" in n or "metric" in n or "number" in n:
        return "Headline metrics (KPI values with labels)"
    if "title only" in n or "headline only" in n or n.endswith(" only"):
        return "Headline with free area below for one chart, table, KPI cards or process steps"
    if "title" in n and "content" in n:
        return "Headline plus bullets, one chart, one table or one image"
    if is_title_layout or ("title" in n and ("slide" in n or n.strip() == "title")) or "cover" in n:
        return "Opening slide with deck title and subtitle"
    if "blank" in n:
        return "Blank slide"
    if fields:
        kinds = [f["type"] for f in fields if not f.get("is_title")]
        if kinds.count("content") >= 2:
            return f"Multi-column layout ({kinds.count('content')} content areas): {name}"
        if "picture" in kinds:
            return f"Layout with an image area: {name}"
        if "content" in kinds:
            return f"Headline plus one content area (bullets, chart, table, image): {name}"
        if kinds.count("text") >= 2:
            return f"Text layout with {kinds.count('text')} text areas: {name}"
    return f"General purpose layout: {name}"


# --------------------------------------------------------------------------- generation

# Body placeholders covering at least this share of the slide also accept charts, tables and images.
LARGE_BODY_SHARE = 0.25


def layout_fields(layout: Any, slide_area: int = 0) -> list[dict[str, Any]]:
    """Fillable placeholders of a layout with generated field names, in reading order."""
    raw: list[dict[str, Any]] = []
    has_object = any(ph.placeholder_format.type in (PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.CHART, PP_PLACEHOLDER.TABLE,
                                                    PP_PLACEHOLDER.PICTURE) for ph in layout.placeholders)  # fmt: skip
    for ph in layout.placeholders:
        pf = ph.placeholder_format
        if pf.type in EXCLUDED_TYPES or pf.type not in TYPE_MAP:
            continue
        ftype, base = TYPE_MAP[pf.type]
        w, h = int(ph.width or 0), int(ph.height or 0)
        big = slide_area and w * h >= LARGE_BODY_SHARE * slide_area
        if ftype == "text" and base == "body" and big and not has_object:
            ftype, base = "content", "content"
        raw.append(
            {
                "base": base,
                "idx": pf.idx,
                "type": ftype,
                "ph": ph,
                "is_title": pf.type in TITLE_TYPES,
                "pos": (int(ph.top or 0), int(ph.left or 0)),
            }
        )
    raw.sort(key=lambda f: (not f["is_title"], f["pos"][1] // 914400, f["pos"][0]))
    groups: dict[str, list[dict[str, Any]]] = {}
    for f in raw:
        groups.setdefault(f["base"], []).append(f)
    for base, items in groups.items():
        if len(items) == 1:
            items[0]["name"] = base
        elif len(items) == 2 and base == "content" and abs(items[0]["pos"][0] - items[1]["pos"][0]) < 914400:
            left, right = sorted(items, key=lambda f: f["pos"][1])
            left["name"], right["name"] = "left", "right"
        else:
            for i, f in enumerate(sorted(items, key=lambda f: (f["pos"][0] // 457200, f["pos"][1])), 1):
                f["name"] = base if i == 1 else f"{base}{i}"
    # keep document order of the placeholders for stable output
    return sorted(raw, key=lambda f: (not f["is_title"], f["pos"][0], f["pos"][1]))


def is_vertical(ph: Any) -> bool:
    """Vertical-text placeholders (type or orient="vert"); such layouts are disabled by default."""
    if ph.placeholder_format.type in (
        PP_PLACEHOLDER.VERTICAL_TITLE,
        PP_PLACEHOLDER.VERTICAL_BODY,
        PP_PLACEHOLDER.VERTICAL_OBJECT,
    ):
        return True
    el = ph._element.find(f"{qn('p:nvSpPr')}/{qn('p:nvPr')}/{qn('p:ph')}")
    return el is not None and el.get("orient") == "vert"


def body_font_pt(layout: Any) -> float:
    """Level-1 body text size of the layout's master (for text in synthetic free areas)."""
    vals = layout.slide_master._element.xpath("./p:txStyles/p:bodyStyle/a:lvl1pPr/a:defRPr/@sz")
    return min(24.0, int(vals[0]) / 100.0) if vals else 18.0


def _scheme_lookup(prs: PresentationT, layout: Any, key: str) -> str | None:
    colors = _scheme_colors(prs)
    master_map = layout.slide_master._element.find(qn("p:clrMap"))
    mapping = dict(master_map.attrib) if master_map is not None else {}
    ovr = layout._element.find(f"{qn('p:clrMapOvr')}/{qn('a:overrideClrMapping')}")
    if ovr is not None:
        mapping.update(ovr.attrib)
    return colors.get(mapping.get(key, key))


def _bg_color(prs: PresentationT, layout: Any) -> str | None:
    """Solid background color of the layout (or its master) if it can be determined."""
    for el in (layout._element, layout.slide_master._element):
        bg = el.find(f"{qn('p:cSld')}/{qn('p:bg')}")
        if bg is None:
            continue
        fill = bg.find(f"{qn('p:bgPr')}/{qn('a:solidFill')}")
        if fill is None:
            ref = bg.find(qn("p:bgRef"))
            fill = ref
        if fill is None:
            return None  # picture or gradient background: unknown
        srgb = fill.find(qn("a:srgbClr"))
        if srgb is not None:
            return "#" + srgb.get("val", "FFFFFF").upper()
        scheme = fill.find(qn("a:schemeClr"))
        if scheme is not None:
            return _scheme_lookup(prs, layout, scheme.get("val", "bg1"))
        return None
    return _scheme_lookup(prs, layout, "bg1")


def layout_dark_flags(prs: PresentationT) -> dict[int, bool]:
    """True for layouts with a dark background (light text)."""
    text_colors = layout_text_colors(prs)
    out: dict[int, bool] = {}
    for index, layout in enumerate(all_layouts(prs)):
        bg = _bg_color(prs, layout)
        if bg is not None:
            out[index] = luminance(bg) < 0.45
        else:
            out[index] = luminance(text_colors.get(index, "#404040")) > 0.6
    return out


def _free_area(layout: Any, title_ph: Any, slide_w: int, slide_h: int) -> list[int] | None:
    """Area below the title, above footers, aligned with the title's left/right edges."""
    if title_ph is None or not title_ph.height:
        return None
    left = int(title_ph.left or slide_w * 0.05)
    width = int(title_ph.width or slide_w * 0.9)
    top = int(title_ph.top or 0) + int(title_ph.height) + int(slide_h * 0.03)
    bottom = int(slide_h * 0.92)
    for ph in layout.placeholders:
        if ph.placeholder_format.type in EXCLUDED_TYPES and ph.top and int(ph.top) > top:
            bottom = min(bottom, int(ph.top) - int(slide_h * 0.015))
    if bottom - top < slide_h * 0.3 or width < slide_w * 0.4:
        return None
    return [left, top, width, bottom - top]


def generate_catalog(
    prs: PresentationT,
    template_id: str,
    display_name: str,
    assets: dict[str, str] | None = None,
) -> dict[str, Any]:
    """Build a draft catalog dict (``catalog.generated.json`` content)."""
    layouts: dict[str, Any] = {}
    used: set[str] = set()
    slide_w, slide_h = int(prs.slide_width), int(prs.slide_height)
    dark = layout_dark_flags(prs)
    titles = title_layouts(prs)
    multi_master = len(prs.slide_masters) > 1
    for index, layout in enumerate(all_layouts(prs)):
        name = layout.name or f"layout {index}"
        base_id = slugify(name, "_")
        lid, n = base_id, 2
        while lid in used:
            lid, n = f"{base_id}_{n}", n + 1
        used.add(lid)
        fields = layout_fields(layout, slide_w * slide_h)
        placeholders: dict[str, Any] = {}
        title_ph = None
        for f in fields:
            spec: dict[str, Any] = {"idx": f["idx"], "type": f["type"]}
            ph = f["ph"]
            if f["is_title"] and title_ph is None:
                title_ph = ph
            if f["type"] in ("text", "content"):
                w = int(ph.width or slide_w * 0.85)
                h = int(ph.height or (slide_h * (0.15 if f["is_title"] else 0.55)))
                font = placeholder_font_pt(ph, layout, f["is_title"])
                max_chars, max_bullets = estimate_limits(w, h, font)
                if f["is_title"]:
                    max_chars = min(max_chars, 90)
                spec["max_chars"] = max_chars
                if not f["is_title"] and f["name"] != "subtitle":
                    spec["max_bullets"] = max_bullets
            placeholders[f["name"]] = spec
        use_when = use_when_for(name, fields, index in titles)
        non_title = [f for f in fields if not f["is_title"]]
        opening_or_divider = index in titles or use_when.startswith(("Section", "Final", "Opening", "A single"))
        if opening_or_divider:
            # big body placeholders on covers/dividers are subtitles, not chart areas
            for f in fields:
                if (
                    f["type"] == "content"
                    and f["base"] == "content"
                    and f["ph"].placeholder_format.type == PP_PLACEHOLDER.BODY
                ):
                    old = f["name"]
                    new = "subtitle" if "subtitle" not in placeholders else "body"
                    spec = placeholders.pop(old)
                    spec["type"] = "text"
                    placeholders[new] = spec
            if "body" in placeholders and "subtitle" not in placeholders and placeholders["body"]["type"] == "text":
                placeholders["subtitle"] = placeholders.pop("body")
        vertical = any(is_vertical(f["ph"]) for f in fields)
        if title_ph is not None and not non_title and not opening_or_divider:
            area = _free_area(layout, title_ph, slide_w, slide_h)
            if area:
                placeholders["body"] = {"idx": -1, "type": "content", "area": area, "max_chars": 600, "max_bullets": 6}
                use_when = "Headline with free area below for one chart, table, KPI cards or process steps"
        if multi_master:
            use_when += f" [master: {layout.slide_master.name or 'unnamed'}]"
        layouts[lid] = {
            "layout_index": index,
            "layout_name": name,
            "enabled": bool(placeholders) and not vertical,
            "use_when": use_when,
            "dark": dark.get(index, False),
            "placeholders": placeholders,
        }
    return {
        "template": template_id,
        "display_name": display_name,
        "version": "generated",
        "description": f"Auto-generated catalog for {display_name}. Curate by saving an edited copy as catalog.json.",
        "chart_palette": theme_palette(prs) or None,
        "chart_font": theme_minor_font(prs),
        "rules": [],
        "assets": dict(assets or {}),
        "layouts": layouts,
    }


FORMATS = {
    "text": "string; use \\n for line breaks",
    "bullets": "list of strings; prefix 2 spaces per sub-level (max 3 levels)",
    "chart_native": (
        "column|bar|stacked|stacked100|line|area|pie|doughnut: {type, categories, series:{name:[numbers]}, "
        "title?, number_format?, data_labels?, y_title?, x_title?, legend?, source?}; "
        "scatter: {type, series:{name:[[x,y]]}}; bubble: {type, series:{name:[[x,y,size]]}}; "
        "waterfall: {type, categories, values, totals?:[index]} (values are deltas; totals are absolute bars). "
        "Editable in PowerPoint (embedded Excel data)"
    ),
    "chart_image": (
        "combo: {type, categories, bars:{name:[..]}, lines:{name:[..]}}; heatmap: {type, x:[..], y:[..], "
        "values:[[..]]}; gantt: {type, tasks:[{name,start:'YYYY-MM-DD',end,group?}]}  "
        "(rendered as image, not editable)"
    ),
    "table": (
        "{columns:[..], rows:[[..]], align?:['left'|'center'|'right'], col_widths?:[relative numbers], "
        "highlight_rows?:[row index], total_row?:bool, source?}  (max 8 columns x 15 rows)"
    ),
    "image": (
        "{image:'<file path or asset id>', fit?:'contain'|'cover', caption?}; "
        "file path = an uploaded or generated PNG/JPEG (e.g. /mnt/user-data/uploads/x.png)"
    ),
    "kpis": (
        "{kpis:[{value:'$4.9M', label:'Q3 revenue', delta?:'+11% QoQ', trend?:'up'|'down'|'flat', "
        "good?:'up'|'down'}], source?}  (2-4 cards; value max 8 chars, label max 40)"
    ),
    "steps": (
        "{steps:[{title:'Discover', text?:'max 90 chars'}], style?:'chevron'|'timeline', source?}  "
        "(3-6 steps; title max 24 chars)"
    ),
}

_ACCEPT_LABEL = {
    "text": "text|bullets",
    "content": "text|bullets|chart|table|image|kpis|steps",
    "picture": "image",
    "chart": "chart",
    "table": "table",
}


def describe_field(ftype: str, max_chars: int, max_bullets: int) -> str:
    """Compact field description, e.g. ``text|bullets, max 450 chars, max 6 bullets``."""
    parts = [_ACCEPT_LABEL.get(ftype, ftype)]
    if max_chars and ftype in ("text", "content"):
        parts.append(f"max {max_chars} chars")
    if max_bullets and ftype in ("text", "content"):
        parts.append(f"max {max_bullets} bullets")
    return ", ".join(parts)


def compact_catalog(
    catalog: Any,
    assets: dict[str, str],
    available: list[dict[str, str]],
    features: dict[str, Any],
    rendered_charts: bool = True,
    palette: list[str] | None = None,
) -> dict[str, Any]:
    """Token-efficient catalog. Disabled layouts are omitted."""
    layouts: dict[str, Any] = {}
    for lid, spec in catalog.layouts.items():
        if not spec.enabled:
            continue
        entry: dict[str, Any] = {
            "use": spec.use_when,
            "fields": {
                name: describe_field(ph.type, ph.max_chars, ph.max_bullets) for name, ph in spec.placeholders.items()
            },
        }
        if spec.dark:
            entry["dark"] = True
        layouts[lid] = entry
    formats = dict(FORMATS)
    if not rendered_charts:
        formats.pop("chart_image")
    out: dict[str, Any] = {
        "template": catalog.template,
        "display_name": catalog.display_name,
        "version": catalog.version,
        "available_templates": available,
        "rules": list(catalog.rules),
        "formats": formats,
        "layouts": layouts,
        "assets": dict(assets),
        "chart_palette": list(palette or catalog.chart_palette or []),
        "features": features,
    }
    return out


def placeholder_bounds(prs: PresentationT) -> dict[int, dict[int, tuple[int, int, int, int]]]:
    """``{layout_index: {idx: (left, top, width, height)}}`` in EMU for every layout placeholder."""
    out: dict[int, dict[int, tuple[int, int, int, int]]] = {}
    for index, layout in enumerate(all_layouts(prs)):
        d: dict[int, tuple[int, int, int, int]] = {}
        for ph in layout.placeholders:
            d[ph.placeholder_format.idx] = (
                int(ph.left or 0),
                int(ph.top or 0),
                int(ph.width or Emu(0)),
                int(ph.height or Emu(0)),
            )
        out[index] = d
    return out


def title_layouts(prs: PresentationT) -> set[int]:
    """Layout indexes that are opening/title layouts (have a CENTER_TITLE placeholder)."""
    out = set()
    for index, layout in enumerate(all_layouts(prs)):
        if any(ph.placeholder_format.type == PP_PLACEHOLDER.CENTER_TITLE for ph in layout.placeholders):
            out.add(index)
    return out
