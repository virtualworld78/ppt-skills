"""Slide plan validation. Errors and warnings are returned as data, never raised."""

from __future__ import annotations

import datetime as dt
from collections.abc import Callable
from dataclasses import dataclass, field
from typing import Any

from pydantic import ValidationError

from .models import (
    ACCEPTS,
    CHART_TYPES,
    IMAGE_CHART_TYPES,
    BubbleChart,
    CategoryChart,
    ChartAdapter,
    ComboChart,
    GanttChart,
    HeatmapChart,
    ImageValue,
    KpiCards,
    LayoutSpec,
    PlaceholderSpec,
    ScatterChart,
    Steps,
    Table,
    WaterfallChart,
    classify_value,
)

MAX_ERRORS = 20
MAX_LEVELS = 4  # bullet levels 0..3
MAX_CATEGORIES = 12
MAX_CATEGORIES_LINE = 60
MAX_SERIES = 6
MAX_POINTS = 200
MAX_HEATMAP = 20
MAX_TASKS = 25
TABLE_MAX_COLS = 8
TABLE_MAX_ROWS = 15
TABLE_MAX_CELL = 80
EMU_PER_PX = 9525
UPSCALE_WARN = 1.5
MAX_KPIS = 4
KPI_VALUE_CHARS = 8
KPI_LABEL_CHARS = 40
MAX_STEPS = 6
STEP_TITLE_CHARS = 24
STEP_TEXT_CHARS = 90

# ref -> (path, (width_px, height_px)) or None
ImageLookup = Callable[[str], tuple[Any, tuple[int, int]] | None]


@dataclass
class FieldValue:
    """A validated content value for one layout field."""

    name: str
    spec: PlaceholderSpec
    kind: str  # text | bullets | chart | table | image | kpis | steps
    value: Any  # str | list[str] | chart model | Table | ImageValue
    image_size: tuple[int, int] | None = None
    is_asset: bool = False
    path: Any = None


@dataclass
class PlannedSlide:
    number: int
    layout_id: str
    layout: LayoutSpec
    fields: dict[str, FieldValue]
    notes: str | None = None


@dataclass
class ValidationResult:
    title: str = ""
    template_id: str | None = None
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    slides: list[PlannedSlide] = field(default_factory=list)
    entry: Any = None  # the TemplateEntry validated against; render with the same object

    @property
    def ok(self) -> bool:
        return not self.errors


def _err(n: int | str, layout: str, fld: str, problem: str, fix: str) -> str:
    prefix = "Deck" if n == "deck" else f"Slide {n} ({layout})"
    fix = fix.rstrip(".")
    return f"{prefix}.{fld}: {problem}. {fix}."


def _one_of(items: list[str], limit: int = 25) -> str:
    items = list(items)
    s = ", ".join(items[:limit])
    return s + (", ..." if len(items) > limit else "")


_CONTROL = ({chr(c) for c in range(32)} - {"\t", "\n", "\r"}) | {"\x7f"}


def has_control_chars(value: Any) -> bool:
    """True if any string inside ``value`` contains control characters (invalid in OOXML)."""
    if isinstance(value, str):
        return any(ch in _CONTROL for ch in value)
    if isinstance(value, dict):
        return any(has_control_chars(k) or has_control_chars(v) for k, v in value.items())
    if isinstance(value, list | tuple):
        return any(has_control_chars(v) for v in value)
    return False


def _pydantic_problem(exc: ValidationError) -> str:
    parts = []
    for e in exc.errors()[:2]:
        loc = ".".join(str(x) for x in e.get("loc", ()))
        msg = e.get("msg", "invalid")
        parts.append(f"{loc} {msg.lower()}" if loc else msg.lower())
    return "; ".join(parts)


# --------------------------------------------------------------------------- text


def bullet_level(item: str) -> int:
    """Indent level = leading spaces // 2."""
    return (len(item) - len(item.lstrip(" "))) // 2


def text_stats(kind: str, value: Any) -> tuple[int, int, int]:
    """(chars, bullets, max_level) for a text or bullets value."""
    if kind == "text":
        lines = [ln for ln in value.split("\n") if ln.strip()]
        return len(value.strip()), max(1, len(lines)) if value.strip() else 0, 0
    items = [str(i) for i in value]
    chars = sum(len(i.strip()) for i in items)
    levels = [bullet_level(i) for i in items] or [0]
    return chars, len(items), max(levels)


def check_text(n: int, lid: str, name: str, spec: PlaceholderSpec, kind: str, value: Any) -> tuple[list, list]:
    errors, warnings = [], []
    chars, bullets, level = text_stats(kind, value)
    if spec.max_chars and chars > spec.max_chars:
        errors.append(_err(n, lid, name, f"text has {chars} chars, max {spec.max_chars}", "Shorten the text"))
    elif spec.max_chars and chars >= 0.9 * spec.max_chars:
        warnings.append(f"Slide {n} ({lid}).{name}: text uses {chars} of {spec.max_chars} chars")
    if kind == "bullets" and spec.max_bullets and bullets > spec.max_bullets:
        errors.append(
            _err(
                n,
                lid,
                name,
                f"{bullets} bullets, max {spec.max_bullets}",
                "Use fewer bullets or split the slide",
            )
        )
    if level >= MAX_LEVELS:
        errors.append(
            _err(
                n,
                lid,
                name,
                f"bullet indented {level + 1} levels, max {MAX_LEVELS}",
                "Reduce the indentation",
            )
        )
    return errors, warnings


# --------------------------------------------------------------------------- charts


def chart_problems(chart: Any, rendered_enabled: bool = True) -> list[tuple[str, str]]:
    """(problem, fix) pairs for chart limits."""
    out: list[tuple[str, str]] = []
    if chart.type in IMAGE_CHART_TYPES and not rendered_enabled:
        return [(f"{chart.type} charts are disabled", "Use a native chart type such as column, bar or line")]

    def cats(categories: list[str], limit: int = MAX_CATEGORIES) -> None:
        if not 1 <= len(categories) <= limit:
            out.append((f"chart has {len(categories)} categories, need 1-{limit}", "Reduce categories or split"))

    def series_count(n: int) -> None:
        if not 1 <= n <= MAX_SERIES:
            out.append((f"chart has {n} series, need 1-{MAX_SERIES}", "Reduce the number of series"))

    def lengths(series: dict[str, list[float]], n_cats: int) -> None:
        for name, vals in series.items():
            if len(vals) != n_cats:
                out.append(
                    (
                        f"series '{name}' has {len(vals)} values but {n_cats} categories",
                        "Give exactly one value per category",
                    )
                )

    if isinstance(chart, CategoryChart):
        cats(chart.categories, MAX_CATEGORIES_LINE if chart.type in ("line", "area") else MAX_CATEGORIES)
        series_count(len(chart.series))
        lengths(chart.series, len(chart.categories))
        if chart.type in ("pie", "doughnut"):
            if len(chart.series) != 1:
                out.append(
                    (
                        f"{chart.type} chart needs exactly 1 series, got {len(chart.series)}",
                        "Use one series or a column chart",
                    )
                )
            if any(v < 0 for vals in chart.series.values() for v in vals):
                out.append((f"{chart.type} values must be 0 or positive", "Use a column or waterfall chart"))
    elif isinstance(chart, ScatterChart | BubbleChart):
        series_count(len(chart.series))
        for name, pts in chart.series.items():
            if not 1 <= len(pts) <= MAX_POINTS:
                out.append((f"series '{name}' has {len(pts)} points, need 1-{MAX_POINTS}", "Reduce the points"))
        if isinstance(chart, BubbleChart) and any(p[2] < 0 for pts in chart.series.values() for p in pts):
            out.append(("bubble sizes must be 0 or positive", "Use positive sizes"))
    elif isinstance(chart, WaterfallChart):
        cats(chart.categories)
        if len(chart.values) != len(chart.categories):
            out.append(
                (
                    f"waterfall has {len(chart.values)} values but {len(chart.categories)} categories",
                    "Give one value per category",
                )
            )
        bad = [i for i in chart.totals if not 0 <= i < len(chart.categories)]
        if bad:
            out.append((f"totals index {bad[0]} out of range", "Use 0-based category indexes"))
    elif isinstance(chart, ComboChart):
        cats(chart.categories)
        series_count(len(chart.bars) + len(chart.lines))
        if not chart.bars or not chart.lines:
            out.append(("combo chart needs at least one bar and one line series", "Add both or use a native chart"))
        lengths({**chart.bars, **chart.lines}, len(chart.categories))
    elif isinstance(chart, HeatmapChart):
        if not 1 <= len(chart.x) <= MAX_HEATMAP or not 1 <= len(chart.y) <= MAX_HEATMAP:
            out.append(
                (
                    f"heatmap is {len(chart.y)} x {len(chart.x)}, max {MAX_HEATMAP} x {MAX_HEATMAP}",
                    "Reduce the grid",
                )
            )
        if len(chart.values) != len(chart.y) or any(len(r) != len(chart.x) for r in chart.values):
            out.append(("heatmap values must be one row per y label with one value per x label", "Fix the values"))
    elif isinstance(chart, GanttChart):
        if not 1 <= len(chart.tasks) <= MAX_TASKS:
            out.append((f"gantt has {len(chart.tasks)} tasks, need 1-{MAX_TASKS}", "Reduce the tasks"))
        for t in chart.tasks:
            try:
                s, e = dt.date.fromisoformat(t.start), dt.date.fromisoformat(t.end)
            except ValueError:
                out.append((f"task '{t.name}' has invalid dates", "Use YYYY-MM-DD"))
                continue
            if s > e:
                out.append((f"task '{t.name}' starts after it ends", "Make start <= end"))
    return out


# --------------------------------------------------------------------------- tables


def table_problems(table: Table) -> list[tuple[str, str]]:
    """(problem, fix) pairs for table limits."""
    out: list[tuple[str, str]] = []
    ncols = len(table.columns)
    if not 1 <= ncols <= TABLE_MAX_COLS:
        out.append((f"table has {ncols} columns, need 1-{TABLE_MAX_COLS}", "Remove columns or split the table"))
    nrows = len(table.rows)
    if not 1 <= nrows <= TABLE_MAX_ROWS:
        out.append((f"table has {nrows} rows, need 1-{TABLE_MAX_ROWS}", "Split across two slides"))
    for i, row in enumerate(table.rows):
        if len(row) != ncols:
            out.append((f"row {i} has {len(row)} cells but {ncols} columns", "Give every row one cell per column"))
            break
    long_cells = [c for c in [*table.columns, *(x for r in table.rows for x in r)] if len(_cell(c)) > TABLE_MAX_CELL]
    if long_cells:
        out.append((f"a cell has {len(_cell(long_cells[0]))} chars, max {TABLE_MAX_CELL}", "Shorten the cell text"))
    if table.align is not None and len(table.align) != ncols:
        out.append((f"align has {len(table.align)} entries for {ncols} columns", "Give one alignment per column"))
    if table.col_widths is not None:
        if len(table.col_widths) != ncols:
            out.append((f"col_widths has {len(table.col_widths)} entries for {ncols} columns", "Give one per column"))
        elif any(w <= 0 for w in table.col_widths):
            out.append(("col_widths must be positive", "Use relative positive numbers"))
    bad = [i for i in table.highlight_rows if not 0 <= i < nrows]
    if bad:
        out.append((f"highlight_rows index {bad[0]} out of range", "Use 0-based body row indexes"))
    return out


def _cell(v: Any) -> str:
    return "" if v is None else str(v)


# --------------------------------------------------------------------------- main


def _upscale(size: tuple[int, int], bounds: tuple[int, int, int, int] | None, fit: str) -> float:
    if not bounds or not size[0] or not size[1]:
        return 1.0
    w, h = bounds[2], bounds[3]
    sx, sy = w / (size[0] * EMU_PER_PX), h / (size[1] * EMU_PER_PX)
    return max(sx, sy) if fit == "cover" else min(sx, sy)


def validate_plan(
    raw: Any,
    library: Any,
    image_lookup: ImageLookup,
    max_slides: int = 40,
    rendered_charts_enabled: bool = True,
) -> ValidationResult:
    """Validate a raw plan dict against the template catalog. Collects up to 20 errors."""
    res = ValidationResult()
    if not isinstance(raw, dict):
        res.errors.append(_err("deck", "", "plan", "plan must be an object", "Send {title, slides, template?}"))
        return res
    title = raw.get("title")
    if not isinstance(title, str) or not title.strip():
        res.errors.append(_err("deck", "", "title", "title is required", "Provide a deck title"))
    elif has_control_chars(title):
        res.errors.append(_err("deck", "", "title", "title contains control characters", "Remove them"))
    else:
        res.title = title.strip()

    template = raw.get("template")
    try:
        entry = library.get(template or None)
        res.template_id = entry.id
        res.entry = entry
    except KeyError:
        res.errors.append(
            _err(
                "deck",
                "",
                "template",
                f"unknown template '{template}'",
                f"Use one of: {_one_of(library.ids())}",
            )
        )
        return _finish(res)

    slides = raw.get("slides")
    if not isinstance(slides, list) or not 1 <= len(slides) <= max_slides:
        count = len(slides) if isinstance(slides, list) else 0
        res.errors.append(
            _err(
                "deck",
                "",
                "slides",
                f"{count} slides, need 1-{max_slides}",
                f"Provide 1 to {max_slides} slides",
            )
        )
        if not isinstance(slides, list) or not slides:
            return _finish(res)
        slides = slides[:max_slides]

    layouts = entry.enabled_layouts()
    for n, s in enumerate(slides, start=1):
        _validate_slide(n, s, entry, layouts, image_lookup, rendered_charts_enabled, res)

    if len(slides) > 25:
        res.warnings.append(f"Deck has {len(slides)} slides; consider a shorter deck (25 or fewer)")
    if res.slides and entry.title_layouts and res.slides[0].layout.layout_index not in entry.title_layouts:
        res.warnings.append(f"Slide 1 ({res.slides[0].layout_id}): first slide is not a title layout")
    return _finish(res)


def _finish(res: ValidationResult) -> ValidationResult:
    res.errors = res.errors[:MAX_ERRORS]
    if res.errors:
        res.slides = []
    return res


def _validate_slide(
    n: int,
    s: Any,
    entry: Any,
    layouts: dict[str, LayoutSpec],
    image_lookup: ImageLookup,
    rendered_enabled: bool,
    res: ValidationResult,
) -> None:
    if not isinstance(s, dict):
        res.errors.append(_err(n, "?", "slide", "slide must be an object", "Use {layout, content, notes?}"))
        return
    lid = s.get("layout")
    if not isinstance(lid, str) or not lid:
        res.errors.append(_err(n, "?", "layout", "missing layout", "Set layout to a catalog layout id"))
        return
    for key in s:
        if key not in ("layout", "content", "notes"):
            res.errors.append(_err(n, lid, key, "unknown key", "Use only layout, content and notes"))
    if lid not in layouts:
        res.errors.append(_err(n, lid, "layout", f"unknown layout '{lid}'", f"Use one of: {_one_of(list(layouts))}"))
        return
    spec = layouts[lid]
    content = s.get("content", {})
    notes = s.get("notes")
    if notes is not None and not isinstance(notes, str):
        res.errors.append(_err(n, lid, "notes", "notes must be a string", "Pass speaker notes as text"))
        notes = None
    elif notes and has_control_chars(notes):
        res.errors.append(_err(n, lid, "notes", "notes contain control characters", "Remove them"))
        notes = None
    if not isinstance(content, dict):
        res.errors.append(_err(n, lid, "content", "content must be an object", "Map field names to values"))
        return

    fields: dict[str, FieldValue] = {}
    for name, value in content.items():
        ph = spec.placeholders.get(name)
        if ph is None:
            res.errors.append(
                _err(n, lid, name, f"unknown field '{name}'", f"Use one of: {_one_of(list(spec.placeholders))}")
            )
            continue
        fv = _validate_value(n, lid, name, ph, value, entry, image_lookup, rendered_enabled, spec, res)
        if fv is not None:
            fields[name] = fv

    if "title" in spec.placeholders:
        tv = content.get("title")
        empty = tv is None or (isinstance(tv, str) and not tv.strip()) or (isinstance(tv, list) and not tv)
        if empty:
            res.errors.append(_err(n, lid, "title", "title is required", "Add a title"))

    res.slides.append(PlannedSlide(n, lid, spec, fields, notes))


def _validate_value(
    n: int,
    lid: str,
    name: str,
    ph: PlaceholderSpec,
    value: Any,
    entry: Any,
    image_lookup: ImageLookup,
    rendered_enabled: bool,
    spec: LayoutSpec,
    res: ValidationResult,
) -> FieldValue | None:
    if has_control_chars(value):
        res.errors.append(_err(n, lid, name, "value contains control characters", "Remove them"))
        return None
    kind = classify_value(value)
    if ph.type == "picture" and isinstance(value, str):
        kind, value = "image", {"image": value}
    if kind is None:
        res.errors.append(
            _err(
                n,
                lid,
                name,
                "unrecognized value",
                "Use text, bullets, chart, table, image, kpis or steps as described in formats",
            )
        )
        return None
    accepted = ACCEPTS[ph.type]
    if kind not in accepted:
        res.errors.append(_err(n, lid, name, f"{kind} not accepted by {ph.type} field", f"Use {' or '.join(accepted)}"))
        return None

    if kind in ("text", "bullets"):
        errs, warns = check_text(n, lid, name, ph, kind, value)
        res.errors.extend(errs)
        res.warnings.extend(warns)
        return FieldValue(name, ph, kind, value)

    if kind == "chart":
        ctype = value.get("type")
        if ctype not in CHART_TYPES:
            res.errors.append(
                _err(n, lid, name, f"unknown chart type '{ctype}'", f"Use one of: {', '.join(CHART_TYPES)}")
            )
            return None
        try:
            chart = ChartAdapter.validate_python(value)
        except ValidationError as exc:
            res.errors.append(
                _err(
                    n,
                    lid,
                    name,
                    f"invalid {ctype} chart: {_pydantic_problem(exc)}",
                    "Fix the chart data per formats",
                )
            )
            return None
        problems = chart_problems(chart, rendered_enabled)
        for problem, fix in problems:
            res.errors.append(_err(n, lid, name, problem, fix))
        if problems:
            return None
        if chart.type in IMAGE_CHART_TYPES:
            res.warnings.append(f"Slide {n} ({lid}).{name}: {chart.type} chart rendered as image (not editable)")
        return FieldValue(name, ph, kind, chart)

    if kind == "table":
        try:
            table = Table.model_validate(value)
        except ValidationError as exc:
            res.errors.append(
                _err(
                    n,
                    lid,
                    name,
                    f"invalid table: {_pydantic_problem(exc)}",
                    "Fix the table per formats.table",
                )
            )
            return None
        problems = table_problems(table)
        for problem, fix in problems:
            res.errors.append(_err(n, lid, name, problem, fix))
        return None if problems else FieldValue(name, ph, kind, table)

    if kind in ("kpis", "steps"):
        return _validate_component(n, lid, name, ph, kind, value, res)

    # image
    try:
        img = ImageValue.model_validate(value)
    except ValidationError as exc:
        res.errors.append(_err(n, lid, name, f"invalid image: {_pydantic_problem(exc)}", "Use {image, fit?, caption?}"))
        return None
    ref = img.image
    size: tuple[int, int] | None = None
    is_asset = False
    path = None
    if ref in entry.assets:
        is_asset = True
        path = entry.assets[ref].path
        size = _asset_size(path)
    else:
        found = image_lookup(ref)
        if found is None:
            res.errors.append(
                _err(
                    n,
                    lid,
                    name,
                    f"image '{ref}' not found or not a readable image",
                    "Use an existing PNG/JPEG file path or a catalog asset id",
                )
            )
            return None
        path, size = found
    fit = img.fit or ("cover" if is_asset and ph.type == "picture" else "contain")
    bounds = _field_bounds(entry, spec, ph)
    if size and _upscale(size, bounds, fit) > UPSCALE_WARN:
        res.warnings.append(f"Slide {n} ({lid}).{name}: image is upscaled more than 1.5x and may look blurry")
    fv = FieldValue(name, ph, "image", img, size, is_asset)
    fv.path = path
    return fv


def _field_bounds(entry: Any, spec: LayoutSpec, ph: PlaceholderSpec) -> tuple[int, int, int, int] | None:
    if ph.idx < 0 and ph.area:
        return tuple(ph.area)  # type: ignore[return-value]
    return entry.bounds.get(spec.layout_index, {}).get(ph.idx)


def component_problems(kind: str, comp: Any) -> list[tuple[str, str]]:
    """(problem, fix) pairs for KPI cards and process steps."""
    out: list[tuple[str, str]] = []
    if kind == "kpis":
        if not 2 <= len(comp.kpis) <= MAX_KPIS:
            out.append((f"{len(comp.kpis)} KPI cards, need 2-{MAX_KPIS}", "Use 2 to 4 KPIs or split"))
        for k in comp.kpis:
            if len(k.value) > KPI_VALUE_CHARS:
                out.append(
                    (
                        f"KPI value '{k.value}' has {len(k.value)} chars, max {KPI_VALUE_CHARS}",
                        "Abbreviate (4.9M, +12%)",
                    )
                )
            if len(k.label) > KPI_LABEL_CHARS:
                out.append((f"KPI label has {len(k.label)} chars, max {KPI_LABEL_CHARS}", "Shorten the label"))
            if k.delta and len(k.delta) > KPI_LABEL_CHARS:
                out.append((f"KPI delta has {len(k.delta)} chars, max {KPI_LABEL_CHARS}", "Shorten the delta"))
    else:
        if not 3 <= len(comp.steps) <= MAX_STEPS:
            out.append((f"{len(comp.steps)} steps, need 3-{MAX_STEPS}", "Merge or split steps"))
        for st in comp.steps:
            if len(st.title) > STEP_TITLE_CHARS:
                out.append(
                    (f"step title '{st.title[:20]}' has {len(st.title)} chars, max {STEP_TITLE_CHARS}", "Shorten it")
                )
            if st.text and len(st.text) > STEP_TEXT_CHARS:
                out.append((f"step text has {len(st.text)} chars, max {STEP_TEXT_CHARS}", "Shorten it"))
    return out


def _validate_component(
    n: int, lid: str, name: str, ph: PlaceholderSpec, kind: str, value: Any, res: ValidationResult
) -> FieldValue | None:
    model = KpiCards if kind == "kpis" else Steps
    try:
        comp = model.model_validate(value)
    except ValidationError as exc:
        res.errors.append(_err(n, lid, name, f"invalid {kind}: {_pydantic_problem(exc)}", f"Fix per formats.{kind}"))
        return None
    problems = component_problems(kind, comp)
    for problem, fix in problems:
        res.errors.append(_err(n, lid, name, problem, fix))
    return None if problems else FieldValue(name, ph, kind, comp)


def _asset_size(path: Any) -> tuple[int, int] | None:
    try:
        from PIL import Image

        with Image.open(path) as im:
            return im.size
    except Exception:
        return None
