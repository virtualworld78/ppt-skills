"""Template library: bundled + user-registered templates, .potx conversion, catalogs, palette and fonts."""

from __future__ import annotations

import io
import json
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from pptx import Presentation
from pydantic import ValidationError

from . import paths
from .catalog_gen import (
    all_layouts,
    generate_catalog,
    layout_dark_flags,
    layout_text_colors,
    placeholder_bounds,
    slugify,
    theme_minor_font,
    theme_palette,
    title_layouts,
)
from .models import Catalog

TEMPLATE_EXT = (".pptx", ".potx", ".pptm", ".potm")
ASSET_EXT = (".png", ".jpg", ".jpeg")
POTX_CT = b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
PPTM_CT = b"application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"
POTM_CT = b"application/vnd.ms-powerpoint.template.macroEnabled.main+xml"
PPTX_CT = b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
SHARED_ASSETS = "_shared_assets"
FALLBACK_PALETTE = ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47"]


class TemplateError(Exception):
    """A template that cannot be loaded."""


@dataclass
class Asset:
    path: Path
    description: str


@dataclass
class TemplateEntry:
    """Everything needed to validate and render against one template."""

    id: str
    origin: str  # "bundled" | "user" | "deck"
    master: Path
    folder: Path | None
    pptx_bytes: bytes
    catalog: Catalog
    catalog_source: str  # "curated" | "generated"
    palette: list[str]
    font: str
    assets: dict[str, Asset]
    bounds: dict[int, dict[int, tuple[int, int, int, int]]]
    title_layouts: set[int]
    slide_size: tuple[int, int]
    text_colors: dict[int, str]
    dark: dict[int, bool] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    catalog_path: Path | None = None

    @property
    def display_name(self) -> str:
        return self.catalog.display_name or self.id

    def enabled_layouts(self) -> dict[str, Any]:
        """Enabled layout specs by id."""
        return {k: v for k, v in self.catalog.layouts.items() if v.enabled}


def to_pptx_bytes(data: bytes) -> bytes:
    """Convert .potx/.pptm/.potm bytes to plain .pptx bytes in memory (macros are dropped)."""
    src = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            if "vbaProject" in item.filename or item.filename.endswith("vbaProject.bin.rels"):
                continue
            blob = src.read(item.filename)
            if item.filename == "[Content_Types].xml":
                for ct in (POTX_CT, PPTM_CT, POTM_CT):
                    blob = blob.replace(ct, PPTX_CT)
                blob = blob.replace(
                    b'<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>', b""
                )
            elif item.filename == "ppt/_rels/presentation.xml.rels":
                blob = re.sub(rb"<Relationship [^>]*vbaProject[^>]*/>", b"", blob)
            dst.writestr(item, blob)
    return out.getvalue()


potx_to_pptx = to_pptx_bytes


def remove_all_slides(prs: Any) -> None:
    """Remove existing slides from a presentation."""
    id_list = prs.slides._sldIdLst
    for sld_id in list(id_list):
        prs.part.drop_rel(sld_id.rId)
        id_list.remove(sld_id)


def _derive_description(stem: str) -> str:
    return stem.replace("_", " ").replace("-", " ").strip().capitalize()


def _load_assets(folder: Path, into: dict[str, Asset]) -> None:
    if not folder.is_dir():
        return
    descriptions: dict[str, str] = {}
    meta = folder / "assets.json"
    if meta.exists():
        try:
            data = json.loads(meta.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                descriptions = {str(k): str(v) for k, v in data.items()}
        except (OSError, ValueError):
            pass
    for p in sorted(folder.iterdir()):
        if p.is_file() and p.suffix.lower() in ASSET_EXT:
            into[p.stem] = Asset(p, descriptions.get(p.stem) or _derive_description(p.stem))


def open_presentation_bytes(raw: bytes, name: str = "file") -> tuple[Any, bytes]:
    """Open any PowerPoint package (pptx/potx/pptm/potm) and return (Presentation, pptx bytes)."""
    if not zipfile.is_zipfile(io.BytesIO(raw)):
        raise TemplateError(f"{name} is not a valid PowerPoint file (.ppt must be converted first)")
    data = to_pptx_bytes(raw)
    try:
        prs = Presentation(io.BytesIO(data))
    except Exception as exc:
        raise TemplateError(f"{name} cannot be opened: {type(exc).__name__}: {exc}") from exc
    return prs, data


def build_entry(
    template_id: str,
    raw: bytes,
    *,
    origin: str,
    master: Path,
    folder: Path | None = None,
    display_name: str | None = None,
    shared_assets: Path | None = None,
    keep_slides: bool = False,
) -> TemplateEntry:
    """Load a template (or an existing deck when ``keep_slides``) into a :class:`TemplateEntry`."""
    prs, _data = open_presentation_bytes(raw, master.name)
    if not all_layouts(prs):
        raise TemplateError("template has no slide layouts")
    if not keep_slides:
        remove_all_slides(prs)
    buf = io.BytesIO()
    prs.save(buf)
    clean = buf.getvalue()

    assets: dict[str, Asset] = {}
    if shared_assets is not None:
        _load_assets(shared_assets, assets)
    if folder is not None:
        _load_assets(folder / "assets", assets)

    warnings: list[str] = []
    curated_path = folder / "catalog.json" if folder is not None else None
    catalog_path: Path | None = None
    if curated_path is not None and curated_path.exists():
        try:
            catalog = Catalog.model_validate(json.loads(curated_path.read_text(encoding="utf-8")))
        except (ValueError, ValidationError) as exc:
            raise TemplateError(f"catalog.json is invalid: {_short_error(exc)}") from exc
        source = "curated"
        catalog_path = curated_path
        if catalog.template != template_id:
            warnings.append(f"catalog.json 'template' is '{catalog.template}', expected '{template_id}'")
            catalog.template = template_id
    else:
        display = display_name or (folder.name if folder is not None else master.stem)
        cat_dict = generate_catalog(prs, template_id, display, {k: a.description for k, a in assets.items()})
        catalog = Catalog.model_validate(cat_dict)
        source = "generated"
        if origin != "deck":
            gen_dir = folder if (folder is not None and origin == "user") else paths.catalogs_dir()
            name = "catalog.generated.json" if gen_dir == folder else f"{template_id}.catalog.generated.json"
            catalog_path = gen_dir / name
            _write_json(catalog_path, cat_dict, warnings)

    for aid, desc in catalog.assets.items():
        if aid in assets:
            assets[aid].description = desc

    bounds = placeholder_bounds(prs)
    _check_catalog(catalog, prs, bounds, warnings)
    dark = layout_dark_flags(prs)
    for spec in catalog.layouts.values():
        if spec.dark is None:
            spec.dark = dark.get(spec.layout_index, False)
    palette = list(catalog.chart_palette or theme_palette(prs) or FALLBACK_PALETTE)
    if len(palette) < 4:
        palette = [*palette, *FALLBACK_PALETTE][:6]
    font = catalog.chart_font or theme_minor_font(prs) or "DejaVu Sans"
    return TemplateEntry(
        id=template_id,
        origin=origin,
        master=master,
        folder=folder,
        pptx_bytes=clean,
        catalog=catalog,
        catalog_source=source,
        palette=palette,
        font=font,
        assets=assets,
        bounds=bounds,
        title_layouts=title_layouts(prs),
        slide_size=(int(prs.slide_width), int(prs.slide_height)),
        text_colors=layout_text_colors(prs),
        dark=dark,
        warnings=warnings,
        catalog_path=catalog_path,
    )


def entry_from_deck(path: Path) -> TemplateEntry:
    """Treat an existing deck as its own template (keeps its slides) for editing / adding slides."""
    return build_entry(slugify(path.stem, "-"), path.read_bytes(), origin="deck", master=path, keep_slides=True)


def _write_json(path: Path, data: dict[str, Any], warnings: list[str]) -> None:
    text = json.dumps(data, indent=2, ensure_ascii=False) + "\n"
    try:
        if path.exists() and path.read_text(encoding="utf-8") == text:
            return
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(text, encoding="utf-8")
    except OSError as exc:
        warnings.append(f"cannot write {path.name}: {exc.strerror or exc}")


def _check_catalog(catalog: Catalog, prs: Any, bounds: dict, warnings: list[str]) -> None:
    layouts = all_layouts(prs)
    for lid, spec in catalog.layouts.items():
        if not 0 <= spec.layout_index < len(layouts):
            warnings.append(f"layout '{lid}': layout_index {spec.layout_index} out of range; disabled")
            spec.enabled = False
            continue
        actual = layouts[spec.layout_index].name
        if spec.layout_name and spec.layout_name != actual:
            warnings.append(f"layout '{lid}': layout_name '{spec.layout_name}' does not match '{actual}'")
        missing = [f for f, ph in spec.placeholders.items() if ph.idx >= 0 and ph.idx not in bounds[spec.layout_index]]
        bad_area = [f for f, ph in spec.placeholders.items() if ph.idx < 0 and not (ph.area and len(ph.area) == 4)]
        if missing or bad_area:
            warnings.append(f"layout '{lid}': placeholder not found for {', '.join(missing + bad_area)}; disabled")
            spec.enabled = False
        elif spec.enabled and not spec.placeholders:
            spec.enabled = False


def _short_error(exc: Exception) -> str:
    if isinstance(exc, ValidationError):
        err = exc.errors()[0]
        loc = ".".join(str(x) for x in err.get("loc", ()))
        return f"{loc}: {err.get('msg')}" if loc else str(err.get("msg"))
    return str(exc).splitlines()[0][:200]


@dataclass
class _Source:
    id: str
    origin: str
    master: Path
    folder: Path | None


class Library:
    """Discovers templates in the bundled folder and the user workspace (user templates win on id clashes)."""

    def __init__(self, roots: list[tuple[Path, str]] | None = None, default_template: str | None = None):
        self.roots = roots or [(paths.BUNDLED_TEMPLATES, "bundled"), (paths.user_templates_dir(), "user")]
        self.default_template = default_template or paths.default_template_id()
        self._sources: dict[str, _Source] = {}
        self._entries: dict[str, TemplateEntry] = {}
        self.errors: dict[str, str] = {}
        self._scan()

    def _scan(self) -> None:
        for root, origin in self.roots:
            if not root.is_dir():
                continue
            for p in sorted(root.iterdir(), key=lambda x: x.name.lower()):
                if p.name.startswith(("_", ".", "~$")):
                    continue
                if p.is_file() and p.suffix.lower() in TEMPLATE_EXT:
                    src = _Source(slugify(p.stem, "-"), origin, p, None)
                elif p.is_dir():
                    masters = [
                        m
                        for m in p.iterdir()
                        if m.is_file() and m.stem == "master" and m.suffix.lower() in TEMPLATE_EXT
                    ]
                    if len(masters) != 1:
                        self.errors[slugify(p.name, "-")] = "folder needs exactly one master.pptx/.potx"
                        continue
                    src = _Source(slugify(p.name, "-"), origin, masters[0], p)
                else:
                    continue
                self._sources[src.id] = src

    def ids(self) -> list[str]:
        return sorted(self._sources)

    def default_id(self) -> str | None:
        if self.default_template in self._sources:
            return self.default_template
        if paths.DEFAULT_TEMPLATE in self._sources:
            return paths.DEFAULT_TEMPLATE
        return min(self._sources) if self._sources else None

    def get(self, template_id: str | None = None) -> TemplateEntry:
        """Return a template (default if ``None``). Raises ``KeyError`` if unknown, TemplateError if broken."""
        tid = template_id or self.default_id()
        if tid is None or tid not in self._sources:
            raise KeyError(tid or "no templates")
        if tid not in self._entries:
            src = self._sources[tid]
            shared = src.master.parent.parent / SHARED_ASSETS if src.folder else src.master.parent / SHARED_ASSETS
            self._entries[tid] = build_entry(
                tid,
                src.master.read_bytes(),
                origin=src.origin,
                master=src.master,
                folder=src.folder,
                shared_assets=shared,
            )
        return self._entries[tid]

    def available(self) -> list[dict[str, str]]:
        """Short list of all templates for the catalog output."""
        out = []
        for tid in self.ids():
            src = self._sources[tid]
            out.append({"id": tid, "origin": src.origin})
        return out
