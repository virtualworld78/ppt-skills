"""Targeted edits on existing decks, preserving formatting. Also the engine for 'prototype mode'
(build a new deck by duplicating, reordering and re-texting a customer's designed sample slides)."""

from __future__ import annotations

import copy
import io
from pathlib import Path
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.parts.chart import ChartPart

from .catalog_gen import all_layouts
from .images import ImageResolver, cover_crop
from .library import entry_from_deck, open_presentation_bytes
from .plan_store import remove_plan


class EditError(Exception):
    """User-facing edit problem."""


# --------------------------------------------------------------------------- addressing


def _slide(prs: Any, n: Any) -> Any:
    if not isinstance(n, int) or not 1 <= n <= len(prs.slides):
        raise EditError(f"slide {n} does not exist; the deck has {len(prs.slides)} slides (1-based)")
    return prs.slides[n - 1]


def _iter_shapes(shapes: Any) -> Any:
    for s in shapes:
        yield s
        if s.shape_type is not None and hasattr(s, "shapes"):
            yield from _iter_shapes(s.shapes)


def find_shape(slide: Any, ref: Any) -> Any:
    """Shape by id (int), name (str), 'ph:<idx>', 'title' or 'body'."""
    shapes = list(_iter_shapes(slide.shapes))
    if isinstance(ref, int):
        for s in shapes:
            if s.shape_id == ref:
                return s
    elif isinstance(ref, str):
        if ref.startswith("ph:") and ref[3:].isdigit():
            idx = int(ref[3:])
            for s in slide.placeholders:
                if s.placeholder_format.idx == idx:
                    return s
        elif ref == "title" and slide.shapes.title is not None:
            return slide.shapes.title
        elif ref == "body":
            for s in slide.placeholders:
                if s.placeholder_format.idx == 1:
                    return s
        for s in shapes:
            if s.name == ref:
                return s
    raise EditError(f"shape {ref!r} not found; use an id or name from inspect_deck.py, 'ph:<idx>' or 'title'")


# --------------------------------------------------------------------------- text


def set_shape_text(shape: Any, lines: list[tuple[str, int]]) -> None:
    """Replace all text, keeping the first paragraph/run formatting (and per-level formatting if present)."""
    if not getattr(shape, "has_text_frame", False) or not shape.has_text_frame:
        raise EditError(f"shape '{shape.name}' has no text")
    txbody = shape.text_frame._txBody
    paras = txbody.findall(qn("a:p"))
    by_level: dict[int, Any] = {}
    for p in paras:
        ppr = p.find(qn("a:pPr"))
        lvl = int(ppr.get("lvl", "0")) if ppr is not None else 0
        by_level.setdefault(lvl, p)
    template_p = paras[0] if paras else etree.SubElement(txbody, qn("a:p"))
    for p in paras:
        txbody.remove(p)
    for text, level in lines or [("", 0)]:
        proto = by_level.get(level, template_p)
        new_p = copy.deepcopy(proto)
        runs = new_p.findall(qn("a:r"))
        rpr = copy.deepcopy(runs[0].find(qn("a:rPr"))) if runs and runs[0].find(qn("a:rPr")) is not None else None
        for child in list(new_p):
            if child.tag in (qn("a:r"), qn("a:br"), qn("a:fld")):
                new_p.remove(child)
        ppr = new_p.find(qn("a:pPr"))
        if level:
            if ppr is None:
                ppr = etree.Element(qn("a:pPr"))
                new_p.insert(0, ppr)
            ppr.set("lvl", str(level))
        elif ppr is not None and "lvl" in ppr.attrib and proto is template_p and level == 0:
            ppr.attrib.pop("lvl")
        r = etree.Element(qn("a:r"))
        if rpr is not None:
            r.append(rpr)
        t = etree.SubElement(r, qn("a:t"))
        t.text = text
        end = new_p.find(qn("a:endParaRPr"))
        if end is not None:
            end.addprevious(r)
        else:
            new_p.append(r)
        txbody.append(new_p)


def to_lines(value: Any) -> list[tuple[str, int]]:
    if isinstance(value, str):
        return [(ln, 0) for ln in value.split("\n")]
    if isinstance(value, list):
        return [(str(v).strip(), (len(str(v)) - len(str(v).lstrip(" "))) // 2) for v in value]
    raise EditError("text must be a string or a list of bullet strings")


def replace_text_in(shapes: Any, find: str, repl: str, match_case: bool = True) -> int:
    """Replace ``find`` in every paragraph (across run boundaries), keeping the first run's formatting."""
    count = 0
    for shape in _iter_shapes(shapes):
        frames = []
        if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            frames.append(shape.text_frame)
        if getattr(shape, "has_table", False) and shape.has_table:
            frames.extend(c.text_frame for r in shape.table.rows for c in r.cells)
        for tf in frames:
            for p in tf.paragraphs:
                count += _replace_in_paragraph(p, find, repl, match_case)
    return count


def _replace_in_paragraph(p: Any, find: str, repl: str, match_case: bool) -> int:
    runs = p.runs
    if not runs:
        return 0
    full = "".join(r.text for r in runs)
    hay, needle = (full, find) if match_case else (full.lower(), find.lower())
    if needle not in hay:
        return 0
    n = hay.count(needle)
    for r in runs:  # try run-local first to keep mixed formatting intact
        h = r.text if match_case else r.text.lower()
        if needle in h:
            r.text = _sub(r.text, find, repl, match_case)
    full2 = "".join(r.text for r in runs)
    if (full2 if match_case else full2.lower()).count(needle) == 0:
        return n
    runs[0].text = _sub(full2, find, repl, match_case)
    for r in runs[1:]:
        r._r.getparent().remove(r._r)
    return n


def _sub(text: str, find: str, repl: str, match_case: bool) -> str:
    if match_case:
        return text.replace(find, repl)
    import re

    return re.sub(re.escape(find), repl.replace("\\", "\\\\"), text, flags=re.I)


# --------------------------------------------------------------------------- slides


def move_slide(prs: Any, n: int, to: int) -> None:
    _slide(prs, n)
    lst = prs.slides._sldIdLst
    items = list(lst)
    to = max(1, min(to, len(items)))
    el = items[n - 1]
    lst.remove(el)
    lst.insert(to - 1, el)


def delete_slides(prs: Any, numbers: list[int]) -> None:
    for n in numbers:
        _slide(prs, n)
    lst = prs.slides._sldIdLst
    items = list(lst)
    for n in sorted(set(numbers), reverse=True):
        el = items[n - 1]
        prs.part.drop_rel(el.rId)
        lst.remove(el)


def duplicate_slide(prs: Any, n: int, to: int | None = None) -> int:
    """Deep-copy slide ``n`` (shapes, pictures, charts with their data, hyperlinks, notes) and insert at ``to``."""
    src = _slide(prs, n)
    new = prs.slides.add_slide(src.slide_layout)
    for shp in list(new.shapes):
        shp._element.getparent().remove(shp._element)
    rid_map: dict[str, str] = {}
    package = prs.part.package
    for rid, rel in src.part.rels.items():
        if rel.reltype in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE):
            continue
        if rel.is_external:
            rid_map[rid] = new.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            continue
        target = rel.target_part
        if rel.reltype == RT.CHART:
            target = _copy_chart_part(package, target)
        rid_map[rid] = new.part.relate_to(target, rel.reltype)
    src_tree = copy.deepcopy(src.shapes._spTree)
    for el in src_tree.iter():
        for attr, val in list(el.attrib.items()):
            if (
                attr.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}")
                and val in rid_map
            ):
                el.set(attr, rid_map[val])
    new_tree = new.shapes._spTree
    for child in list(new_tree):
        new_tree.remove(child)
    for child in src_tree:
        new_tree.append(child)
    bg = src._element.find(f"{qn('p:cSld')}/{qn('p:bg')}")
    if bg is not None:
        new._element.find(qn("p:cSld")).insert(0, copy.deepcopy(bg))
    if src.has_notes_slide and src.notes_slide.notes_text_frame.text:
        new.notes_slide.notes_text_frame.text = src.notes_slide.notes_text_frame.text
    total = len(prs.slides)
    if to is not None and to != total:
        move_slide(prs, total, to)
        return to
    return total


def _copy_chart_part(package: Any, old: Any) -> Any:
    blob = old.blob
    root = etree.fromstring(blob)
    ext = root.find(qn("c:externalData"))
    if ext is not None:
        root.remove(ext)
    new = ChartPart.load(
        package.next_partname(ChartPart.partname_template), old.content_type, package, etree.tostring(root)
    )
    try:
        xlsx = old.chart_workbook.xlsx_part
        if xlsx is not None:
            new.chart_workbook.update_from_xlsx_blob(xlsx.blob)
    except (KeyError, AttributeError):
        pass
    return new


# --------------------------------------------------------------------------- images, charts, tables


def replace_image(slide: Any, shape: Any, path: Path, fit: str = "cover") -> None:
    """Swap the picture, keeping the frame position/size (cover-crop by default so nothing distorts)."""
    from PIL import Image

    blip = shape._element.find(f".//{qn('a:blip')}")
    if blip is None:
        raise EditError(f"shape '{shape.name}' is not a picture")
    _, rid = slide.part.get_or_add_image_part(str(path))
    blip.set(qn("r:embed"), rid)
    with Image.open(path) as im:
        iw, ih = im.size
    if fit == "cover":
        cl, cr, ct, cb = cover_crop(iw, ih, int(shape.width), int(shape.height))
    else:
        cl = cr = ct = cb = 0.0
        from .images import contain_rect

        left, top, w, h = contain_rect(iw, ih, (int(shape.left), int(shape.top), int(shape.width), int(shape.height)))
        shape.left, shape.top, shape.width, shape.height = left, top, w, h
    shape.crop_left, shape.crop_right, shape.crop_top, shape.crop_bottom = cl, cr, ct, cb


def update_chart(shape: Any, categories: list[Any], series: dict[str, list[float]], number_format: str | None) -> None:
    if not getattr(shape, "has_chart", False) or not shape.has_chart:
        raise EditError(f"shape '{shape.name}' is not a chart")
    data = CategoryChartData(number_format=number_format) if number_format else CategoryChartData()
    data.categories = [str(c) for c in categories]
    for name, vals in series.items():
        if len(vals) != len(categories):
            raise EditError(f"series '{name}' has {len(vals)} values for {len(categories)} categories")
        data.add_series(name, vals)
    shape.chart.replace_data(data)


def update_table(shape: Any, rows: list[list[Any]], start_row: int = 0) -> None:
    if not getattr(shape, "has_table", False) or not shape.has_table:
        raise EditError(f"shape '{shape.name}' is not a table")
    tbl = shape.table
    nrows, ncols = len(tbl.rows), len(tbl.columns)
    if start_row + len(rows) > nrows:
        raise EditError(f"table has {nrows} rows; cannot write {len(rows)} rows from row {start_row}")
    for r, row in enumerate(rows):
        for c, val in enumerate(row[:ncols]):
            set_shape_text_cell(tbl.cell(start_row + r, c), "" if val is None else str(val))


def set_shape_text_cell(cell: Any, text: str) -> None:
    tf = cell.text_frame
    p = tf.paragraphs[0]
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.text = text
    for extra in tf.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)


# --------------------------------------------------------------------------- add slide from the deck's layouts


def add_layout_slide(prs: Any, deck_path_bytes: bytes, op: dict[str, Any], base_dir: Path | None) -> int:
    """Add a slide using one of the deck's own layouts (ids from inspect_deck.py 'deck_layouts')."""
    import tempfile

    from .renderer import RenderStats, render_slide
    from .tables import default_table_style
    from .validator import validate_plan

    with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as tmp:
        tmp.write(deck_path_bytes)
        tmp_path = Path(tmp.name)
    try:
        entry = entry_from_deck(tmp_path)
    finally:
        tmp_path.unlink(missing_ok=True)

    class _One:
        def get(self, _tid: Any = None) -> Any:
            return entry

        def ids(self) -> list[str]:
            return [entry.id]

    plan = {
        "title": "edit",
        "slides": [
            {
                "layout": op.get("layout"),
                "content": op.get("content", {}),
                **({"notes": op["notes"]} if op.get("notes") else {}),
            }
        ],
    }
    res = validate_plan(plan, _One(), ImageResolver(base_dir))
    if not res.ok:
        raise EditError("; ".join(res.errors))
    render_slide(prs, all_layouts(prs), entry, res.slides[0], default_table_style(prs), RenderStats())
    total = len(prs.slides)
    to = op.get("position")
    if isinstance(to, int) and to != total:
        move_slide(prs, total, to)
        return to
    return total


# --------------------------------------------------------------------------- driver


def apply_ops(src: Path, ops: list[dict[str, Any]], base_dir: Path | None = None) -> tuple[bytes, list[str]]:
    """Apply operations in order. Raises EditError('op <i> (<name>): ...') on the first failure."""
    prs, _data = open_presentation_bytes(src.read_bytes(), src.name)
    resolver = ImageResolver(base_dir)
    log: list[str] = []
    for i, op in enumerate(ops, 1):
        name = op.get("op")
        try:
            log.append(_apply(prs, op, resolver, base_dir))
        except EditError as exc:
            raise EditError(f"op {i} ({name}): {exc}") from exc
        except (KeyError, TypeError, ValueError) as exc:
            raise EditError(f"op {i} ({name}): invalid arguments ({type(exc).__name__}: {exc})") from exc
    remove_plan(prs)  # the embedded plan no longer matches after manual edits
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue(), log


def _apply(prs: Any, op: dict[str, Any], resolver: ImageResolver, base_dir: Path | None) -> str:
    name = op.get("op")
    if name == "replace_text":
        slides = op.get("slides") or list(range(1, len(prs.slides) + 1))
        n = sum(
            replace_text_in(_slide(prs, s).shapes, op["find"], op["replace"], op.get("match_case", True))
            for s in slides
        )
        if op.get("notes", False):
            for s in slides:
                sl = _slide(prs, s)
                if sl.has_notes_slide:
                    n += replace_text_in(sl.notes_slide.shapes, op["find"], op["replace"], op.get("match_case", True))
        if n == 0 and op.get("required", False):
            raise EditError(f"text {op['find']!r} not found")
        return f"replace_text: {n} replacement(s)"
    if name == "set_text":
        slide = _slide(prs, op["slide"])
        shape = find_shape(slide, op["shape"])
        value = op.get("bullets", op.get("text"))
        set_shape_text(shape, to_lines(value))
        return f"set_text: slide {op['slide']} shape {shape.name!r}"
    if name == "set_notes":
        _slide(prs, op["slide"]).notes_slide.notes_text_frame.text = op.get("text", "")
        return f"set_notes: slide {op['slide']}"
    if name == "delete_slides":
        delete_slides(prs, list(op["slides"]))
        return f"delete_slides: {op['slides']}"
    if name == "move_slide":
        move_slide(prs, op["slide"], op["to"])
        return f"move_slide: {op['slide']} -> {op['to']}"
    if name == "duplicate_slide":
        at = duplicate_slide(prs, op["slide"], op.get("to"))
        return f"duplicate_slide: {op['slide']} -> new slide {at}"
    if name == "delete_shape":
        slide = _slide(prs, op["slide"])
        shape = find_shape(slide, op["shape"])
        shape._element.getparent().remove(shape._element)
        return f"delete_shape: slide {op['slide']} {shape.name!r}"
    if name == "replace_image":
        slide = _slide(prs, op["slide"])
        shape = find_shape(slide, op["shape"])
        found = resolver(op["image"])
        if found is None:
            raise EditError(f"image {op['image']!r} not found or unreadable")
        replace_image(slide, shape, found[0], op.get("fit", "cover"))
        return f"replace_image: slide {op['slide']} {shape.name!r}"
    if name == "update_chart":
        shape = find_shape(_slide(prs, op["slide"]), op["shape"])
        update_chart(shape, op["categories"], op["series"], op.get("number_format"))
        return f"update_chart: slide {op['slide']} {shape.name!r}"
    if name == "update_table":
        shape = find_shape(_slide(prs, op["slide"]), op["shape"])
        update_table(shape, op["rows"], op.get("start_row", 0))
        return f"update_table: slide {op['slide']} {shape.name!r}"
    if name == "add_slide":
        buf = io.BytesIO()
        prs.save(buf)
        at = add_layout_slide(prs, buf.getvalue(), op, base_dir)
        return f"add_slide: layout {op.get('layout')!r} at {at}"
    raise EditError(
        f"unknown op {name!r}; use replace_text, set_text, set_notes, delete_slides, move_slide, duplicate_slide, "
        "delete_shape, replace_image, update_chart, update_table, add_slide"
    )


def open_deck(path: Path) -> Any:
    prs, _ = open_presentation_bytes(path.read_bytes(), path.name)
    return prs


__all__ = ["EditError", "Presentation", "apply_ops", "open_deck"]
