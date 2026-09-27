"""Dev helper: create realistic 'customer' templates for tests, entirely with python-pptx (no external files).

- Acme.potx        light corporate template: custom theme colors + fonts, renamed layouts, brand band on master
- Nightfall.pptx   dark template (dark master background, swapped color map) that also contains sample slides
- PurpleSampleDeck.pptx  a 'designed' deck whose content lives in free text boxes (exercises prototype mode)
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "tests" / "fixtures" / "customer"
POTX_CT = b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
PPTX_CT = b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"


def _set_theme(prs, accents: list[str], dk2: str, lt2: str, major: str, minor: str, name: str) -> None:
    part = prs.slide_masters[0].part.part_related_by(RT.THEME)
    root = etree.fromstring(part.blob)
    scheme = root.find(f".//{qn('a:clrScheme')}")
    scheme.set("name", name)
    for i, hex_ in enumerate(accents, 1):
        el = scheme.find(qn(f"a:accent{i}"))
        for child in list(el):
            el.remove(child)
        etree.SubElement(el, qn("a:srgbClr")).set("val", hex_)
    for tag, hex_ in (("a:dk2", dk2), ("a:lt2", lt2)):
        el = scheme.find(qn(tag))
        for child in list(el):
            el.remove(child)
        etree.SubElement(el, qn("a:srgbClr")).set("val", hex_)
    fonts = root.find(f".//{qn('a:fontScheme')}")
    fonts.find(f"{qn('a:majorFont')}/{qn('a:latin')}").set("typeface", major)
    fonts.find(f"{qn('a:minorFont')}/{qn('a:latin')}").set("typeface", minor)
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _widescreen(prs) -> None:
    """Switch to 16:9 and stretch master/layout placeholders horizontally."""
    old_w = prs.slide_width
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    fx = prs.slide_width / old_w
    for master in prs.slide_masters:
        for shape_owner in [master, *master.slide_layouts]:
            for sh in shape_owner.placeholders:
                xfrm = sh._element.spPr.find(qn("a:xfrm"))
                if xfrm is None or xfrm.find(qn("a:off")) is None:
                    continue  # inherits from the master, which is scaled already
                off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
                off.set("x", str(int(int(off.get("x")) * fx)))
                ext.set("cx", str(int(int(ext.get("cx")) * fx)))


def _master_band(prs, hex_: str, top: bool = True) -> None:
    m = prs.slide_masters[0]
    y = 0 if top else prs.slide_height - Inches(0.18)
    scratch = prs.slides.add_slide(prs.slide_layouts[6])  # masters have no add_shape: build on a slide, move
    band = scratch.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, y, prs.slide_width, Inches(0.18))
    band.fill.solid()
    band.fill.fore_color.rgb = RGBColor.from_string(hex_)
    band.line.fill.background()
    el = band._element
    el.getparent().remove(el)
    m.shapes._spTree.insert(2, el)  # behind placeholders
    sld_id = prs.slides._sldIdLst[-1]
    prs.part.drop_rel(sld_id.rId)
    prs.slides._sldIdLst.remove(sld_id)


def _dark_background(prs, hex_: str) -> None:
    m = prs.slide_masters[0]
    csld = m._element.find(qn("p:cSld"))
    bg = csld.find(qn("p:bg"))
    if bg is not None:
        csld.remove(bg)
    bg = etree.SubElement(csld, qn("p:bg"))
    csld.remove(bg)
    csld.insert(0, bg)
    bgpr = etree.SubElement(bg, qn("p:bgPr"))
    fill = etree.SubElement(bgpr, qn("a:solidFill"))
    etree.SubElement(fill, qn("a:srgbClr")).set("val", hex_)
    etree.SubElement(bgpr, qn("a:effectLst"))
    cmap = m._element.find(qn("p:clrMap"))
    cmap.set("bg1", "dk1")
    cmap.set("tx1", "lt1")
    cmap.set("bg2", "dk2")
    cmap.set("tx2", "lt2")


def _save_potx(prs, path: Path) -> None:
    buf = io.BytesIO()
    prs.save(buf)
    src = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            blob = src.read(item.filename)
            if item.filename == "[Content_Types].xml":
                blob = blob.replace(PPTX_CT, POTX_CT)
            dst.writestr(item, blob)


def acme() -> None:
    prs = Presentation()
    _widescreen(prs)
    _set_theme(prs, ["C8102E", "1D3557", "F4A261", "2A9D8F", "8D99AE", "E9C46A"], "1D3557", "F1FAEE",
               "Georgia", "Arial", "Acme")  # fmt: skip
    _master_band(prs, "C8102E")
    names = {0: "Cover", 1: "Headline + Body", 2: "Chapter Divider", 3: "Two Columns", 4: "Compare",
             5: "Headline Only", 7: "Content with Caption", 8: "Picture with Caption"}  # fmt: skip
    for i, layout in enumerate(prs.slide_layouts):
        if i in names:
            layout.name = names[i]
    _save_potx(prs, OUT / "Acme.potx")


def nightfall() -> None:
    prs = Presentation()
    _widescreen(prs)
    _set_theme(prs, ["38BDF8", "A78BFA", "F472B6", "34D399", "FBBF24", "94A3B8"], "0F172A", "E2E8F0",
               "Segoe UI Semibold", "Segoe UI", "Nightfall")  # fmt: skip
    _dark_background(prs, "0B1120")
    _master_band(prs, "38BDF8", top=False)
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = "Sample cover"
    s.placeholders[1].text = "Sample subtitle"
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "Sample content slide"
    s.placeholders[1].text = "Sample bullet"
    prs.save(OUT / "Nightfall.pptx")


def prototype_deck() -> None:
    """A 'designed' sample deck: blank layouts, text boxes and shapes (no placeholders)."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]

    def box(slide, text, x, y, w, h, size, bold=False, color="1F2937"):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tb.text_frame.word_wrap = True
        run = tb.text_frame.paragraphs[0].add_run()
        run.text = text
        run.font.size, run.font.bold = Pt(size), bold
        run.font.color.rgb = RGBColor.from_string(color)
        return tb

    s = prs.slides.add_slide(blank)
    band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    band.fill.solid()
    band.fill.fore_color.rgb = RGBColor(0x5B, 0x21, 0xB6)
    box(s, "Presentation title", 0.8, 2.6, 11, 1.2, 44, True, "FFFFFF")
    box(s, "Subtitle | Date", 0.8, 3.9, 11, 0.6, 20, False, "E9D5FF")
    s = prs.slides.add_slide(blank)
    box(s, "Slide headline goes here", 0.6, 0.4, 12, 0.9, 30, True, "5B21B6")
    for i in range(3):
        card = s.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.6 + i * 4.1), Inches(1.8), Inches(3.8), Inches(4.4)
        )
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(0xF3, 0xE8, 0xFF)
        card.line.fill.background()
        box(s, f"Pillar {i + 1}", 0.8 + i * 4.1, 2.0, 3.4, 0.6, 20, True, "5B21B6")
        box(s, "Short description of this pillar in one or two lines.", 0.8 + i * 4.1, 2.8, 3.4, 2.5, 14)
    s = prs.slides.add_slide(blank)
    box(s, "Big number statement", 0.6, 0.4, 12, 0.9, 30, True, "5B21B6")
    box(s, "87%", 0.6, 2.0, 6, 2.5, 120, True, "5B21B6")
    box(s, "of customers renew in year one", 6.8, 2.8, 5.8, 1.5, 24)
    prs.save(OUT / "PurpleSampleDeck.pptx")


if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    acme()
    nightfall()
    prototype_deck()
    for p in sorted(OUT.iterdir()):
        print(p.name, p.stat().st_size)
