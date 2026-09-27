# Customer templates and sample decks

When a user uploads a .pptx, .potx, .pptm or .potm and says "use our template", "make it look like this" or "on our brand", treat the file as a template.
A legacy .ppt is converted with LibreOffice first.

## 1. Register

```bash
python register_template.py /mnt/user-data/uploads/Acme.potx --default --gallery
```

The output includes:
- `template`: the id to use in plans (the `--default` flag makes it the session default).
- `layouts`: usable layouts with field names, types and limits. Layouts come from **every** slide master.
  Vertical-text layouts and layouts with no fillable placeholders are skipped.
- `palette` / `font`: the theme accent colors and body font. Charts, KPI cards and steps use them automatically.
- `design_hint.recommended_mode`: `layout` or `prototype` (see below).
- `gallery.preview.contact_sheet`: **look at it**. It shows every layout filled with its field names, so you
  can see where the title, body, pictures and dark or light backgrounds are.
- `catalog_file`: the generated catalog.

Layout ids are slugs of the customer's layout names (for example "Headline + Body" becomes `headline_body`).

## 2a. Layout mode (preferred)

Write the plan against the registered layouts and build with `build_deck.py`. Everything in the template is kept:
masters, logos, backgrounds, fonts, colors, footers and slide size.
- Pick layouts by their `use` text and fields. The `dark` flag marks dark-background layouts, which suit covers and dividers.
- Title-only layouts get a free-area `body` field for full-width charts, KPI cards and steps.
- If a layout id or field name is unclear, render the gallery or run `inspect_deck.py` on the template.

### Curating (optional, improves results for repeat use)

Copy `catalog.generated.json` to `catalog.json` in the same folder, then edit it:
- Rename layout keys (the ids), improve `use_when`, fix `max_chars` / `max_bullets`, and disable layouts you don't want (`"enabled": false`).
- Add up to 10 brand `rules` (for example "Use sentence case titles") and a `chart_palette` if the brand wants
  chart colors that differ from the theme.
- Field `idx` values must match the placeholders. Keep them as generated.

`catalog.json` takes precedence from then on. You can register again at any time and the curated catalog is kept.

## 2b. Prototype mode (the design lives in designed sample slides)

Use this when the file is a designed sample deck: text boxes, shapes, cards and big numbers placed directly on
slides, rather than a template with good layouts. Build the new deck by cloning and re-texting those slides:

1. Run `inspect_deck.py <original.pptx>` (`prototype_source` from register). It lists every slide's shapes with `id`,
   `name`, `kind` and current `text`.
2. Map each planned slide to the sample slide whose design fits it best.
3. Write `ops.json`:
   - `duplicate_slide` the prototypes you need, in order (`to` sets the position).
   - `set_text` on each shape by id (keeps font, size and color), `update_chart` / `update_table` / `replace_image`.
   - `delete_slides` for any unused originals, and `move_slide` to reorder. Remember that numbers refer to the deck *after* earlier ops.
4. Run `edit_deck.py <original.pptx> ops.json --out /mnt/user-data/outputs/<Name>.pptx --preview` and check the contact sheet.

Tips:
- Keep text lengths close to the sample text so nothing overflows. Check the preview.
- If the template has good layouts **and** designed samples, combine them: build in layout mode, then use
  `edit_deck.py` with `add_slide` / `duplicate_slide` for special slides.

## Aspect ratio and fonts

- Slide size comes from the template (for example 4:3 templates stay 4:3).
- Theme fonts are used as-is. If the sandbox lacks the font, previews substitute a similar one, but the .pptx still
  uses the customer font on their machines.
