# Slide plan schema

```json
{
  "title": "Q3 2026 Business Review",
  "template": "sititech-corporate",
  "slides": [
    {"layout": "<layout id from catalog.py>", "content": {"<field>": <value>}, "notes": "speaker notes (optional)"}
  ]
}
```

- `template` is optional. If you leave it out, the session default is used (`register_template.py --default` sets it).
- `content` keys must be field names of that layout. Fields you leave out are removed from the slide, so no empty
  placeholders are left behind.
- If the layout has a `title` field, the title is required.

## Value types by field type

| Field type (catalog) | Accepts |
|---|---|
| `text` | text, bullets |
| `content` | text, bullets, chart, table, image, kpis, steps |
| `picture` | image (a plain string path is accepted too) |
| `chart` / `table` | chart / table |

**text**: `"One line\nSecond line"`
**bullets**: `["Top level", "  Sub level (2 spaces per level)", "Another point"]` (max 4 levels)
**chart**: `{"type": "column", "categories": [...], "series": {"Revenue": [...]}, "number_format": "$#,##0.0,,\"M\"", "data_labels": true, "legend": false, "source": "Source: ..."}`. See charts-and-visuals.md.
**table**: `{"columns": [...], "rows": [[...]], "total_row": true, "highlight_rows": [0], "align": [...], "col_widths": [...], "source": "..."}`. Max 8 columns x 15 rows and 80 characters per cell.
**image**: `{"image": "/mnt/user-data/uploads/shot.png", "fit": "contain", "caption": "Dashboard, 30 Sep 2026"}`
- The path can be absolute, relative to the plan file, a file name in uploads, or a catalog **asset id** (for example `logo_color`).
- `fit`: `contain` (no cropping, the default for content fields) or `cover` (fills the area and crops, the default for picture fields showing assets).

**kpis**: `{"kpis": [{"value": "$4.9M", "label": "Q3 revenue", "delta": "+11% QoQ", "trend": "up", "good": "up"}], "source": "..."}`
- Use 2-4 cards, with a value of at most 8 characters and a label of at most 40.
- `trend` is inferred from the sign of `delta` if you leave it out. Set `good: "down"` for metrics where down is good (cost, churn).

**steps**: `{"steps": [{"title": "Discover", "text": "Interview 20 customers"}], "style": "chevron" | "timeline"}`
- Use 3-6 steps, with a title of at most 24 characters and text of at most 90.

## Sources and captions

- A `source` on a chart, table, kpis or steps value goes into the layout's `source`/`footnote` field if the layout has one.
  Otherwise it becomes a small line under the visual.
- An image `caption` goes into the layout's `caption` field, or under the image.
- A slide can also fill a `source` text field directly.

## Free areas

A generated catalog may add a `body` field with `"idx": -1` to title-only layouts. This is a free area under the title
where native shapes, charts, tables, KPI cards or steps are drawn. Use it for full-width visuals.

## Validation loop

`build_deck.py` returns `{"status": "fix", "errors": [...]}` with messages like
`Slide 4 (two_content).left: text has 412 chars, max 390. Shorten the text.`
Fix all of them and resend the full plan. Warnings (for example "uses 95% of chars") do not block the build.
The review (`review.score`, `review.findings`, `review.needs_data`) is advice for L1 quality.
