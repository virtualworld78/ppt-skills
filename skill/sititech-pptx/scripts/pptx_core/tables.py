"""Native, brand-styled PowerPoint tables (spec §12)."""

from __future__ import annotations

import re
from typing import Any

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

from .models import Table

NUMERIC_RE = re.compile(r"^[+\-]?[\d.,]+[%KMB]?$")
CURRENCY_CHARS = "$€£¥₹ \u00a0"
MAX_ROW_HEIGHT = 411480  # 0.45 in: small tables stay compact at the top of the placeholder
ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
_TCPR_AFTER_LNT = {
    qn(t)
    for t in (
        "a:lnB",
        "a:lnTlToBr",
        "a:lnBlToTr",
        "a:cell3D",
        "a:noFill",
        "a:solidFill",
        "a:gradFill",
        "a:blipFill",
        "a:pattFill",
        "a:grpFill",
        "a:headers",
        "a:extLst",
    )
}


def format_cell(value: Any) -> str:
    """Render a cell value as text (numbers with thousands separators)."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, int):
        return f"{value:,}"
    if isinstance(value, float):
        return f"{value:,.0f}" if value.is_integer() else f"{value:,}"
    return str(value)


def looks_numeric(text: str) -> bool:
    """True if the text looks like a number (currency symbols ignored)."""
    stripped = text.strip().strip(CURRENCY_CHARS)
    return bool(stripped) and bool(NUMERIC_RE.match(stripped)) and any(c.isdigit() for c in stripped)


def auto_align(table: Table) -> list[str]:
    """Per-column alignment: explicit ``align`` or right for >=80% numeric body cells."""
    if table.align:
        return list(table.align)
    out = []
    for c in range(len(table.columns)):
        cells = [format_cell(r[c]) for r in table.rows if c < len(r) and format_cell(r[c]).strip()]
        numeric = sum(looks_numeric(x) for x in cells)
        out.append("right" if cells and numeric / len(cells) >= 0.8 else "left")
    return out


def column_widths(table: Table, total: int) -> list[int]:
    """Absolute EMU widths from relative ``col_widths`` (or equal), summing exactly to ``total``."""
    n = len(table.columns)
    rel = list(table.col_widths) if table.col_widths else [1.0] * n
    s = sum(rel)
    widths = [int(total * w / s) for w in rel]
    widths[-1] += total - sum(widths)
    return widths


def body_font_size(n_rows: int) -> Pt | None:
    """12 pt above 8 body rows, 10 pt above 12, otherwise inherit."""
    if n_rows > 12:
        return Pt(10)
    if n_rows > 8:
        return Pt(12)
    return None


def tint(hex_color: str, amount: float = 0.2) -> RGBColor:
    """Blend ``amount`` of the color with white."""
    h = hex_color.lstrip("#")
    r, g, b = (int(h[i : i + 2], 16) for i in (0, 2, 4))
    mix = [round(255 * (1 - amount) + c * amount) for c in (r, g, b)]
    return RGBColor(*mix)


def _set_top_border(cell: Any, hex_color: str, width_emu: int = 19050) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("a:lnT")):
        tcPr.remove(old)
    ln = etree.SubElement(tcPr, qn("a:lnT"), w=str(width_emu), cap="flat", cmpd="sng")
    tcPr.remove(ln)
    fill = etree.SubElement(ln, qn("a:solidFill"))
    etree.SubElement(fill, qn("a:srgbClr"), val=hex_color.lstrip("#").upper())
    etree.SubElement(ln, qn("a:prstDash"), val="solid")
    for i, child in enumerate(tcPr):
        if child.tag in _TCPR_AFTER_LNT:
            tcPr.insert(i, ln)
            break
    else:
        tcPr.append(ln)


def _style_cell(cell: Any, text: str, align: str, bold: bool, size: Pt | None) -> None:
    cell.text = text
    for p in cell.text_frame.paragraphs:
        p.alignment = ALIGN[align]
        for r in p.runs:
            if bold:
                r.font.bold = True
            if size is not None:
                r.font.size = size


def add_table(
    slide: Any,
    ph: Any,
    table: Table,
    palette: list[str],
    bounds: tuple[int, int, int, int],
    table_style_id: str | None = None,
) -> Any:
    """Create the table in ``ph`` (table placeholder) or at ``bounds`` (removing ``ph``)."""
    n_rows, n_cols = len(table.rows) + 1, len(table.columns)
    left, top, width, height = bounds
    if ph is not None and ph.placeholder_format.type == PP_PLACEHOLDER.TABLE:
        frame = ph.insert_table(n_rows, n_cols)
        frame.left, frame.top, frame.width, frame.height = left, top, width, height
    else:
        frame = slide.shapes.add_table(n_rows, n_cols, left, top, width, height)
        if ph is not None:
            ph._element.getparent().remove(ph._element)
    tbl = frame.table
    if table_style_id:
        style = tbl._tbl.tblPr.find(qn("a:tableStyleId"))
        if style is not None:
            style.text = table_style_id
    for i, w in enumerate(column_widths(table, width)):
        tbl.columns[i].width = w
    row_h = min(height // n_rows, MAX_ROW_HEIGHT)
    for r in tbl.rows:
        r.height = row_h
    frame.height = row_h * n_rows

    aligns = auto_align(table)
    size = body_font_size(len(table.rows))
    highlight = set(table.highlight_rows)
    last = len(table.rows) - 1
    for c, name in enumerate(table.columns):
        _style_cell(tbl.cell(0, c), format_cell(name), aligns[c], False, None)
    for r, row in enumerate(table.rows):
        is_total = table.total_row and r == last
        bold = r in highlight or is_total
        for c in range(n_cols):
            cell = tbl.cell(r + 1, c)
            _style_cell(cell, format_cell(row[c] if c < len(row) else ""), aligns[c], bold, size)
            if r in highlight:
                cell.fill.solid()
                cell.fill.fore_color.rgb = tint(palette[0])
            if is_total:
                _set_top_border(cell, palette[0])
    return frame


def default_table_style(prs: Any) -> str | None:
    """The presentation's default table style id (``a:tblStyleLst@def``), if any."""
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT

    try:
        part = prs.part.part_related_by(RT.TABLE_STYLES)
    except KeyError:
        return None
    root = etree.fromstring(part.blob)
    return root.get("def") or None
