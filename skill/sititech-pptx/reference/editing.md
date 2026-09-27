# Editing existing decks

## Decide the route

| Situation | Route |
|---|---|
| The deck was built by this skill (`inspect_deck.py` shows `has_embedded_plan: true`) | Run `inspect_deck.py deck.pptx --plan-out plan.json`, edit the plan, then `build_deck.py plan.json` |
| Any other deck, small changes (text, numbers, a chart, a slide order) | `edit_deck.py` ops |
| Any other deck, "redo it on our template" / "make it L1" | Run `inspect_deck.py` to get the content, write a new plan, then `build_deck.py` |

`edit_deck.py` removes the embedded plan, because after manual edits the plan no longer matches the deck.

## Addressing shapes

Run `inspect_deck.py deck.pptx` first. Each shape has an `id` (stable, preferred), a `name`, a `kind`, and a
`placeholder.idx` if it is a placeholder. The `shape` value in an op can be:
- an integer id: `12`
- a shape name: `"Chart 3"`
- `"title"`, the slide title placeholder
- `"ph:<idx>"`, a placeholder by idx (for example `"ph:1"` is usually the body)

## Ops

```json
[
  {"op": "replace_text", "find": "FY25", "replace": "FY26", "notes": true},
  {"op": "set_text", "slide": 2, "shape": "title", "text": "Revenue grew 11% on EMEA strength"},
  {"op": "set_text", "slide": 2, "shape": "ph:1", "bullets": ["EMEA +18%", "  Enterprise deals", "APJ flat"]},
  {"op": "update_chart", "slide": 3, "shape": "Chart 5", "categories": ["Q1","Q2","Q3"], "series": {"Revenue": [4.1,4.4,4.9]}},
  {"op": "update_table", "slide": 4, "shape": 7, "rows": [["EMEA","2.1","43%"]], "start_row": 1},
  {"op": "replace_image", "slide": 5, "shape": "Picture 2", "image": "/mnt/user-data/uploads/new.png", "fit": "contain"},
  {"op": "add_slide", "layout": "title_and_content", "content": {"title": "...", "content": {"kpis": [...]}}, "position": 3},
  {"op": "duplicate_slide", "slide": 3, "to": 4},
  {"op": "move_slide", "slide": 6, "to": 2},
  {"op": "delete_slides", "slides": [7, 8]},
  {"op": "delete_shape", "slide": 2, "shape": 9},
  {"op": "set_notes", "slide": 2, "text": "Talk track..."}
]
```

Behavior of each op:
- `replace_text` works across run boundaries and keeps the first run's formatting. It also covers tables, plus notes when `"notes": true`.
  Set `"required": true` to fail when the text is not found.
- `set_text` keeps the paragraph and run formatting of the existing text, including bullet levels.
- `update_chart` replaces the data but keeps the chart formatting. The categories and series lengths must match.
- `add_slide` uses the **deck's own layouts**, with the ids shown in `deck_layouts` of `inspect_deck.py`. It accepts the same
  content values as plans (charts, tables, kpis, steps, images).
- `duplicate_slide` copies the shapes, pictures, charts (with their data), notes and background.

Ops run in order, and a slide number always refers to the deck as it is after the earlier ops.
If any op fails, nothing is saved and you get `status: "fix"` with the failing op. Fix it and resend all the ops.

Finish by running `preview.py` (or pass `--preview`) and check the result.
