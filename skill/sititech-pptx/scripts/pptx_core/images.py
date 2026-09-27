"""Local image handling (verify, normalize, cache) and placement helpers (contain / cover)."""

from __future__ import annotations

import hashlib
import io
from pathlib import Path
from typing import Any

from PIL import Image, ImageOps
from pptx.enum.shapes import PP_PLACEHOLDER

from . import paths

MAX_PIXELS = 50_000_000
Image.MAX_IMAGE_PIXELS = MAX_PIXELS
MAX_SIDE = 2400
MAX_BYTES = 30 * 1024 * 1024
ALLOWED_FORMATS = {"PNG", "JPEG", "MPO", "WEBP", "GIF", "BMP", "TIFF"}


class ImageError(Exception):
    """User-facing image problem (short, actionable message)."""


def normalize_image(data: bytes, max_side: int = MAX_SIDE) -> tuple[bytes, int, int]:
    """Verify with Pillow, fix orientation, downscale, strip metadata, encode PNG. Returns (png, w, h)."""
    try:
        with Image.open(io.BytesIO(data)) as probe:
            fmt = (probe.format or "").upper()
            if fmt not in ALLOWED_FORMATS:
                raise ImageError(f"unsupported image format '{fmt or 'unknown'}'. Use PNG, JPEG, WEBP, GIF or BMP")
            if probe.width * probe.height > MAX_PIXELS:
                raise ImageError("image has too many pixels")
            probe.verify()
        with Image.open(io.BytesIO(data)) as im:
            im.seek(0)
            im.load()
            im = ImageOps.exif_transpose(im)
            has_alpha = im.mode in ("RGBA", "LA", "PA") or (im.mode == "P" and "transparency" in im.info)
            out = im.convert("RGBA" if has_alpha else "RGB")
    except ImageError:
        raise
    except Image.DecompressionBombError as exc:
        raise ImageError("image has too many pixels") from exc
    except Exception as exc:
        raise ImageError("file is not a valid image") from exc
    if max(out.size) > max_side:
        out.thumbnail((max_side, max_side), Image.Resampling.LANCZOS)
    out.info = {}
    buf = io.BytesIO()
    out.save(buf, format="PNG", optimize=True)
    return buf.getvalue(), out.width, out.height


class ImageResolver:
    """Resolves plan image references (file paths) to normalized PNGs in the workspace."""

    def __init__(self, base_dir: Path | None = None):
        self.base_dir = base_dir
        self.cache_dir = paths.work_dir() / "images"
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self._memo: dict[str, tuple[Path, tuple[int, int]] | None] = {}

    def candidates(self, ref: str) -> list[Path]:
        p = Path(ref).expanduser()
        out = [p]
        if not p.is_absolute():
            if self.base_dir is not None:
                out.append(self.base_dir / p)
            out.append(paths.CLAUDE_UPLOADS / p)
            out.append(paths.output_dir() / p)
        return out

    def __call__(self, ref: str) -> tuple[Path, tuple[int, int]] | None:
        if ref in self._memo:
            return self._memo[ref]
        result = None
        for cand in self.candidates(ref):
            try:
                if not cand.is_file() or cand.stat().st_size > MAX_BYTES:
                    continue
                data = cand.read_bytes()
            except OSError:
                continue
            digest = hashlib.sha1(data).hexdigest()[:16]
            target = self.cache_dir / f"{digest}.png"
            try:
                if target.is_file():
                    with Image.open(target) as im:
                        size = im.size
                else:
                    png, w, h = normalize_image(data)
                    target.write_bytes(png)
                    size = (w, h)
            except ImageError:
                continue
            result = (target, size)
            break
        self._memo[ref] = result
        return result


# --------------------------------------------------------------------------- placement


def contain_rect(img_w: int, img_h: int, bounds: tuple[int, int, int, int]) -> tuple[int, int, int, int]:
    """Largest centered rectangle with the image aspect ratio inside ``bounds``."""
    left, top, width, height = bounds
    scale = min(width / img_w, height / img_h)
    w, h = int(img_w * scale), int(img_h * scale)
    return left + (width - w) // 2, top + (height - h) // 2, w, h


def cover_crop(img_w: int, img_h: int, width: int, height: int) -> tuple[float, float, float, float]:
    """(left, right, top, bottom) crop fractions so the image fills ``width`` x ``height``."""
    img_ratio, box_ratio = img_w / img_h, width / height
    if img_ratio > box_ratio:
        excess = 1 - box_ratio / img_ratio
        return excess / 2, excess / 2, 0.0, 0.0
    excess = 1 - img_ratio / box_ratio
    return 0.0, 0.0, excess / 2, excess / 2


def _remove(ph: Any) -> None:
    if ph is None:
        return
    parent = ph._element.getparent()
    if parent is not None:
        parent.remove(ph._element)


def add_picture_at(slide: Any, ph: Any, stream: Any, bounds: tuple[int, int, int, int]) -> Any:
    """Add a picture exactly at ``bounds`` and remove the placeholder (if any)."""
    pic = slide.shapes.add_picture(stream, *bounds)
    _remove(ph)
    return pic


def place_image(slide: Any, ph: Any, path: Path, fit: str, bounds: tuple[int, int, int, int]) -> Any:
    """Place an image with ``contain`` (no cropping, centered) or ``cover`` (fill, cropped) fit."""
    with Image.open(path) as im:
        iw, ih = im.size
    if fit == "contain":
        pic = slide.shapes.add_picture(str(path), *contain_rect(iw, ih, bounds))
        _remove(ph)
        return pic
    left, top, width, height = bounds
    if ph is not None and ph.placeholder_format.type == PP_PLACEHOLDER.PICTURE:
        pic = ph.insert_picture(str(path))
        pic.left, pic.top, pic.width, pic.height = left, top, width, height
    else:
        pic = slide.shapes.add_picture(str(path), left, top, width, height)
        _remove(ph)
    cl, cr, ct, cb = cover_crop(iw, ih, width, height)
    pic.crop_left, pic.crop_right, pic.crop_top, pic.crop_bottom = cl, cr, ct, cb
    return pic
