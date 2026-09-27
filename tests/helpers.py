"""Test helpers: validate + render in one call, reopen decks, make images."""

from __future__ import annotations

import io
from pathlib import Path
from typing import Any

from PIL import Image
from pptx import Presentation
from pptx_core.images import ImageResolver
from pptx_core.renderer import render_deck
from pptx_core.validator import validate_plan


def build(plan: dict, library: Any, base_dir: Path | None = None, rendered: bool = True, embed: bool = False):
    """Validate and render; returns (Presentation, stats, result)."""
    res = validate_plan(plan, library, ImageResolver(base_dir), rendered_charts_enabled=rendered)
    assert res.ok, res.errors
    data, stats = render_deck(res.entry, res, rendered, plan=plan if embed else None)
    return Presentation(io.BytesIO(data)), stats, res


def make_png(path: Path, w: int, h: int, color: str = "red") -> Path:
    Image.new("RGB", (w, h), color).save(path, "PNG")
    return path


def empty_placeholders(prs) -> list[str]:
    out = []
    for n, slide in enumerate(prs.slides, 1):
        for ph in slide.placeholders:
            if ph.has_text_frame and not ph.text_frame.text.strip():
                out.append(f"slide {n}: {ph.name}")
    return out


def save(prs, path: Path) -> Path:
    prs.save(path)
    return path
