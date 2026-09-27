"""Embed the slide plan inside the .pptx (Custom XML part) so a deck can be revised exactly later."""

from __future__ import annotations

import base64
import io
import json
import zlib
from typing import Any

from lxml import etree
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI

NS = "urn:sititech:pptx-plan:v1"
CT_XML = "application/xml"


def embed_plan(prs: Any, plan: dict[str, Any]) -> None:
    """Attach ``plan`` (compressed, base64) as ``/customXml/itemN.xml`` related from the presentation part."""
    remove_plan(prs)
    payload = base64.b64encode(zlib.compress(json.dumps(plan, ensure_ascii=False).encode("utf-8"), 9)).decode()
    root = etree.Element(f"{{{NS}}}plan", nsmap={None: NS})
    root.set("encoding", "zlib+base64")
    root.set("version", "1")
    root.text = payload
    blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    package = prs.part.package
    partname = package.next_partname("/customXml/item%d.xml")
    part = Part(PackURI(partname), CT_XML, package, blob)
    prs.part.relate_to(part, RT.CUSTOM_XML)


def _plan_parts(prs: Any) -> list[tuple[str, Any]]:
    out = []
    for rid, rel in prs.part.rels.items():
        if rel.is_external or rel.reltype != RT.CUSTOM_XML:
            continue
        try:
            root = etree.fromstring(rel.target_part.blob)
        except etree.XMLSyntaxError:
            continue
        if root.tag == f"{{{NS}}}plan":
            out.append((rid, root))
    return out


def read_plan(prs: Any) -> dict[str, Any] | None:
    """Return the embedded plan or ``None``."""
    for _, root in _plan_parts(prs):
        try:
            return json.loads(zlib.decompress(base64.b64decode(root.text or "")).decode("utf-8"))
        except (ValueError, zlib.error):
            return None
    return None


def remove_plan(prs: Any) -> None:
    for rid, _ in _plan_parts(prs):
        prs.part.drop_rel(rid)


def read_plan_from_file(path: Any) -> dict[str, Any] | None:
    from pptx import Presentation

    with open(path, "rb") as fh:
        return read_plan(Presentation(io.BytesIO(fh.read())))
