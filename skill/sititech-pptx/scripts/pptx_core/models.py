"""Pydantic models: slide plan, content values, charts, tables, images and catalogs."""

from __future__ import annotations

import math
from typing import Annotated, Any, Literal

from pydantic import BaseModel, ConfigDict, Field, TypeAdapter, field_validator

# --------------------------------------------------------------------------- charts

NATIVE_CATEGORY_TYPES = ("column", "bar", "stacked", "stacked100", "line", "area", "pie", "doughnut")
NATIVE_TYPES = (*NATIVE_CATEGORY_TYPES, "scatter", "bubble", "waterfall")
IMAGE_CHART_TYPES = ("combo", "heatmap", "gantt")
CHART_TYPES = (*NATIVE_TYPES, *IMAGE_CHART_TYPES)

Number = Annotated[float, Field(allow_inf_nan=False)]


class _Strict(BaseModel):
    model_config = ConfigDict(extra="forbid", allow_inf_nan=False)


class _ChartOptions(_Strict):
    title: str | None = None
    data_labels: bool = False
    number_format: str | None = None
    y_title: str | None = None
    x_title: str | None = None
    legend: bool | None = None
    source: str | None = None


class CategoryChart(_ChartOptions):
    """column, bar, stacked, stacked100, line, area, pie, doughnut."""

    type: Literal["column", "bar", "stacked", "stacked100", "line", "area", "pie", "doughnut"]
    categories: list[str]
    series: dict[str, list[Number]]

    @field_validator("categories", mode="before")
    @classmethod
    def _cats_to_str(cls, v: Any) -> Any:
        return [str(c) for c in v] if isinstance(v, list) else v


class ScatterChart(_ChartOptions):
    type: Literal["scatter"]
    series: dict[str, list[tuple[Number, Number]]]


class BubbleChart(_ChartOptions):
    type: Literal["bubble"]
    series: dict[str, list[tuple[Number, Number, Number]]]


class WaterfallChart(_ChartOptions):
    """Deltas; indexes in ``totals`` are absolute (sub)total bars."""

    type: Literal["waterfall"]
    categories: list[str]
    values: list[Number]
    totals: list[int] = Field(default_factory=list)

    @field_validator("categories", mode="before")
    @classmethod
    def _cats_to_str(cls, v: Any) -> Any:
        return [str(c) for c in v] if isinstance(v, list) else v


class ComboChart(_ChartOptions):
    type: Literal["combo"]
    categories: list[str]
    bars: dict[str, list[Number]] = Field(default_factory=dict)
    lines: dict[str, list[Number]] = Field(default_factory=dict)

    @field_validator("categories", mode="before")
    @classmethod
    def _cats_to_str(cls, v: Any) -> Any:
        return [str(c) for c in v] if isinstance(v, list) else v


class HeatmapChart(_ChartOptions):
    type: Literal["heatmap"]
    x: list[str]
    y: list[str]
    values: list[list[Number]]

    @field_validator("x", "y", mode="before")
    @classmethod
    def _labels_to_str(cls, v: Any) -> Any:
        return [str(c) for c in v] if isinstance(v, list) else v


class GanttTask(_Strict):
    name: str
    start: str
    end: str
    group: str | None = None


class GanttChart(_ChartOptions):
    type: Literal["gantt"]
    tasks: list[GanttTask]


Chart = Annotated[
    CategoryChart | ScatterChart | BubbleChart | WaterfallChart | ComboChart | HeatmapChart | GanttChart,
    Field(discriminator="type"),
]
ChartAdapter: TypeAdapter[Any] = TypeAdapter(Chart)

# --------------------------------------------------------------------------- tables / images

Cell = str | int | float | None


class Table(_Strict):
    columns: list[str]
    rows: list[list[Cell]]
    align: list[Literal["left", "center", "right"]] | None = None
    col_widths: list[Number] | None = None
    highlight_rows: list[int] = Field(default_factory=list)
    total_row: bool = False
    source: str | None = None

    @field_validator("columns", mode="before")
    @classmethod
    def _cols_to_str(cls, v: Any) -> Any:
        return [str(c) for c in v] if isinstance(v, list) else v


class ImageValue(_Strict):
    image: str
    fit: Literal["contain", "cover"] | None = None
    caption: str | None = None


# --------------------------------------------------------------------------- visual components


class Kpi(_Strict):
    value: str
    label: str
    delta: str | None = None
    trend: Literal["up", "down", "flat"] | None = None
    good: Literal["up", "down"] = "up"


class KpiCards(_Strict):
    """2-4 KPI cards drawn as native shapes in theme colors."""

    kpis: list[Kpi]
    source: str | None = None


class Step(_Strict):
    title: str
    text: str | None = None


class Steps(_Strict):
    """3-6 process steps (chevrons) or milestones (timeline) drawn as native shapes."""

    steps: list[Step]
    style: Literal["chevron", "timeline"] = "chevron"
    source: str | None = None


# --------------------------------------------------------------------------- plan


class Slide(BaseModel):
    model_config = ConfigDict(extra="forbid")

    layout: str
    content: dict[str, Any] = Field(default_factory=dict)
    notes: str | None = None


class DeckPlan(BaseModel):
    model_config = ConfigDict(extra="forbid")

    title: str
    template: str | None = None
    slides: list[Slide]


ValueKind = Literal["text", "bullets", "chart", "table", "image", "kpis", "steps"]


def classify_value(value: Any) -> ValueKind | None:
    """Return the content kind of a raw plan value, or ``None`` if unrecognized."""
    if isinstance(value, str):
        return "text"
    if isinstance(value, list):
        return "bullets" if all(isinstance(v, str) for v in value) else None
    if isinstance(value, dict):
        if "kpis" in value:
            return "kpis"
        if "steps" in value:
            return "steps"
        if "type" in value:
            return "chart"
        if "columns" in value or "rows" in value:
            return "table"
        if "image" in value:
            return "image"
    return None


def is_finite(x: float) -> bool:
    """True for finite numbers."""
    return math.isfinite(x)


# --------------------------------------------------------------------------- catalog

FieldType = Literal["text", "content", "picture", "chart", "table"]

ACCEPTS: dict[str, tuple[str, ...]] = {
    "text": ("text", "bullets"),
    "content": ("text", "bullets", "chart", "table", "image", "kpis", "steps"),
    "picture": ("image",),
    "chart": ("chart",),
    "table": ("table",),
}


class PlaceholderSpec(BaseModel):
    model_config = ConfigDict(extra="ignore")

    idx: int
    type: FieldType
    max_chars: int = 0
    max_bullets: int = 0
    # Synthetic field (no placeholder): free area [left, top, width, height] in EMU. Used with idx < 0.
    area: list[int] | None = None


class LayoutSpec(BaseModel):
    model_config = ConfigDict(extra="ignore")

    # Flat index over the layouts of all slide masters (master 1 layouts first, then master 2, ...).
    layout_index: int
    layout_name: str | None = None
    enabled: bool = True
    use_when: str
    dark: bool | None = None
    placeholders: dict[str, PlaceholderSpec] = Field(default_factory=dict)


class Catalog(BaseModel):
    model_config = ConfigDict(extra="ignore")

    template: str
    display_name: str | None = None
    version: str | None = None
    description: str | None = None
    chart_palette: list[str] | None = None
    chart_font: str | None = None
    rules: list[str] = Field(default_factory=list, max_length=10)
    assets: dict[str, str] = Field(default_factory=dict)
    layouts: dict[str, LayoutSpec] = Field(default_factory=dict)

    @field_validator("chart_palette")
    @classmethod
    def _hex(cls, v: list[str] | None) -> list[str] | None:
        if v is None:
            return v
        out = []
        for c in v:
            c = c.strip().lstrip("#")
            if len(c) != 6 or any(ch not in "0123456789abcdefABCDEF" for ch in c):
                raise ValueError(f"invalid hex color '{c}'")
            out.append("#" + c.upper())
        return out or None
