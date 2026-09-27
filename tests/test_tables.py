from __future__ import annotations

from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx_core.models import Table
from pptx_core.tables import (
    auto_align,
    body_font_size,
    column_widths,
    format_cell,
    looks_numeric,
    tint,
)

from tests.helpers import build


def _plan(table: dict) -> dict:
    return {
        "title": "t",
        "slides": [{"layout": "title_and_content", "content": {"title": "Table", "content": table}}],
    }


def test_at08_table_styling(library, entry):
    rows = [[f"Region {i}", f"${i * 1000:,}", f"+{i}%"] for i in range(11)] + [["Total", "$55,000", "+5%"]]
    table = {
        "columns": ["Region", "Revenue", "YoY"],
        "rows": rows,
        "col_widths": [2, 1, 1],
        "highlight_rows": [0, 3],
        "total_row": True,
        "source": "Finance",
    }
    prs, stats, _ = build(_plan(table), library)
    assert stats.tables == 1
    frame = next(s for s in prs.slides[0].shapes if s.has_table)
    tbl = frame.table
    assert len(tbl.rows) == 13 and len(tbl.columns) == 3
    assert tbl.cell(0, 0).text == "Region" and tbl.cell(1, 1).text == "$0"
    # relative widths 2:1:1
    w = [c.width for c in tbl.columns]
    assert sum(w) == frame.width and abs(w[0] - 2 * w[1]) <= 2
    # auto alignment: numeric columns right, text left
    assert tbl.cell(2, 0).text_frame.paragraphs[0].alignment == PP_ALIGN.LEFT
    assert tbl.cell(2, 1).text_frame.paragraphs[0].alignment == PP_ALIGN.RIGHT
    assert tbl.cell(2, 2).text_frame.paragraphs[0].alignment == PP_ALIGN.RIGHT
    # 12 body rows -> 12 pt
    assert tbl.cell(2, 0).text_frame.paragraphs[0].runs[0].font.size.pt == 12
    assert tbl.cell(0, 0).text_frame.paragraphs[0].runs[0].font.size is None
    # highlight rows: tinted fill + bold
    hl = tbl.cell(1, 0)
    assert hl.fill.fore_color.rgb == tint(entry.palette[0])
    assert hl.text_frame.paragraphs[0].runs[0].font.bold is True
    assert tbl.cell(3, 0).text_frame.paragraphs[0].runs[0].font.bold is None
    # total row: bold with top border
    total = tbl.cell(12, 0)
    assert total.text_frame.paragraphs[0].runs[0].font.bold is True
    tcPr = total._tc.tcPr
    assert tcPr.find(qn("a:lnT")) is not None
    # source line below the table
    assert any(s.has_text_frame and s.text_frame.text == "Finance" for s in prs.slides[0].shapes)


def test_table_font_sizes_and_explicit_align(library):
    prs, *_ = build(_plan({"columns": ["A"], "rows": [["x"]] * 13, "align": ["center"]}), library)
    tbl = next(s for s in prs.slides[0].shapes if s.has_table).table
    assert tbl.cell(1, 0).text_frame.paragraphs[0].runs[0].font.size.pt == 10
    assert tbl.cell(1, 0).text_frame.paragraphs[0].alignment == PP_ALIGN.CENTER
    prs, *_ = build(_plan({"columns": ["A"], "rows": [["x"]] * 3}), library)
    tbl = next(s for s in prs.slides[0].shapes if s.has_table).table
    assert tbl.cell(1, 0).text_frame.paragraphs[0].runs[0].font.size is None


def test_border_element_order(library):
    prs, *_ = build(
        _plan({"columns": ["A"], "rows": [["x"], ["y"]], "total_row": True, "highlight_rows": [1]}), library
    )
    tbl = next(s for s in prs.slides[0].shapes if s.has_table).table
    tags = [c.tag.split("}")[1] for c in tbl.cell(2, 0)._tc.tcPr]
    assert tags.index("lnT") < tags.index("solidFill")


def test_helpers():
    assert looks_numeric("$1,200") and looks_numeric("+12%") and looks_numeric("4.9M") and looks_numeric("€ 3")
    assert not looks_numeric("EMEA") and not looks_numeric("-") and not looks_numeric("")
    assert format_cell(1234567) == "1,234,567" and format_cell(2.0) == "2" and format_cell(2.5) == "2.5"
    assert format_cell(None) == "" and format_cell(True) == "True"
    t = Table(columns=["a", "b"], rows=[["x", 1], ["y", 2], ["z", "n/a"], ["w", 3], ["v", 4]])
    assert auto_align(t) == ["left", "right"]
    assert column_widths(Table(columns=["a", "b", "c"], rows=[["1", "2", "3"]]), 100) == [33, 33, 34]
    assert body_font_size(8) is None and body_font_size(9).pt == 12 and body_font_size(13).pt == 10
    assert str(tint("#000000", 0.2)) == "CCCCCC"
