# Charts and visuals

## Native (editable) charts

All native charts embed their data as an Excel workbook, so users can right-click and choose "Edit Data" in PowerPoint.
Colors come from the template theme (or the catalog `chart_palette`) and fonts from the theme.

| Type | Data | Use for |
|---|---|---|
| `column` | `categories`, `series:{name:[..]}` | comparing a few categories or periods (≤ 12) |
| `bar` | same | rankings, long labels (the first category is shown on top) |
| `stacked` / `stacked100` | same, 2+ series | composition, absolute or % |
| `line` / `area` | same (up to 60 categories) | trends over time |
| `pie` / `doughnut` | exactly 1 series, ≥ 0, ≤ 6 slices | parts of a whole |
| `scatter` | `series:{name:[[x,y],..]}` | correlation |
| `bubble` | `series:{name:[[x,y,size],..]}` | 3 variables |
| `waterfall` | `categories`, `values` (deltas), `totals:[index]` | bridges: budget to actual, PY to CY |

Options: `title`, `number_format`, `data_labels`, `legend`, `x_title`, `y_title`, `source`.
- With `data_labels: true`, column, bar and waterfall charts hide the value axis and gridlines for a clean executive look.
- Waterfall: the first bar is usually a total (for example `totals: [0, 4]`). Increases are green, decreases red, and totals use the darkest brand color.
- Number formats are Excel codes:
  - `0%`, `0.0%`, `#,##0`, `$#,##0`
  - millions: `$#,##0.0,,"M"`, thousands: `#,##0,"K"`. These scale the labels while the data stays exact.

## Image charts (not editable, use only when no native type fits)

- `combo`: `{categories, bars:{..}, lines:{..}}`. Use it for two measures with different scales, such as revenue and margin %.
- `heatmap`: `{x:[..], y:[..], values:[[..]]}`, up to 20 x 20.
- `gantt`: `{tasks:[{name, start:"YYYY-MM-DD", end, group?}]}`, up to 25 tasks.

Tell the user that these charts are pictures and cannot be edited as charts.

## From Excel

`excel_to_charts.py data.xlsx` returns:
- `sheets[].blocks[]`: each data block gives you `suggested_chart` (paste it as-is), `alternatives`, a `table` spec
  (formatted numbers, total row detected) and `stats` (total, max/min, first to last change, last period change, top share).
  - `other_series` lists columns that need their own chart because they use different units, such as % vs $.
- `excel_charts[]`: charts that already exist in the workbook, converted to specs with the same type, series and categories.
  Rebuild them as native charts so they match the customer's Excel and stay editable.

Always add `"source": "Source: <file>, sheet <name>"`. Base the action title on `stats`, for example "Orders up 64% in 12 months".

## KPI cards (`kpis`)

Use them for 2-4 headline metrics: the executive summary, a scorecard, or a results slide. The cards are drawn in theme colors,
with a value, a label and a delta arrow (green when good, red when bad). They work on dark and light layouts.

## Process / timeline (`steps`)

- `style: "chevron"` suits processes, phases and plans.
- `style: "timeline"` suits milestones and roadmaps.

Use 3-6 steps, with short titles and one line of text each.

## Layout choices

- Use a full-width visual on a title-only / free-area layout (`body` field) or on title_and_content.
- Put a chart plus a takeaway on `title_chart_takeaways` (Sitech) or `two_content` (chart left, 2-3 bullets right).
- For comparisons (before/after, option A/B), use a comparison layout with headings.
