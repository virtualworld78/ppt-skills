---
name: sititech-pptx
description: Creates and edits executive-quality (L1 / board-level) PowerPoint decks. Use it whenever the user asks for a presentation, deck, slides, pitch, steering-committee or QBR pack, or wants to turn documents, Excel data, charts or screenshots into slides, or to revise or rebrand a .pptx. Default branding is Sititech (corporate, dark and light templates are bundled). If the user uploads their own template or sample deck (.pptx/.potx), that design is used instead. Excel tables and charts become native, editable PowerPoint charts. Includes validation, KPI cards, process visuals, visual QA and format-preserving edits.
---

# Sititech PowerPoint skill

This skill builds on-brand, executive-grade decks by writing a JSON **slide plan** that a deterministic renderer
validates and turns into a .pptx. The renderer uses template layouts, theme fonts and colors, native charts and native tables.
**Never hand-write python-pptx code for a deck. Always go through the scripts below**, because they enforce the template, limits and quality.

Scripts live in `scripts/` next to this file (on Claude.ai this is usually `/mnt/skills/user/sititech-pptx/scripts`).
Run them from that folder: `cd <skill>/scripts && python <script>.py ...`. Every script prints JSON.
Uploads are in `/mnt/user-data/uploads/`. Final files go to `/mnt/user-data/outputs/` (this is the default).

| Script | Purpose |
|---|---|
| `check_env.py` | Checks dependencies. Run it once if an import fails, and install what it lists |
| `catalog.py [--template ID] [--list]` | Layouts, fields, char/bullet limits, formats, rules, palette |
| `register_template.py FILE [--id X] [--default] [--gallery]` | Registers a customer template or sample deck |
| `extract.py FILE` | Text from PDF/DOCX/PPTX/XLSX/CSV/HTML/EML/ZIP and legacy .doc/.xls/.ppt |
| `excel_to_charts.py FILE.xlsx` | Data blocks turned into ready chart/table specs + stats; existing Excel charts converted to native specs |
| `build_deck.py plan.json [--out F] [--preview]` | Validates, renders, and returns an L1 review |
| `preview.py DECK [--slides 1,2]` | Slide PNGs + `contact-sheet.png` for visual QA |
| `inspect_deck.py DECK [--plan-out p.json]` | Shapes, text, charts, tables, layouts; recovers the embedded plan |
| `edit_deck.py DECK ops.json [--out F]` | Format-preserving edits and prototype-mode builds |

## Workflow (new deck)

1. **Understand the ask.** Get the audience, the decision or purpose, the length (default 8-12 slides), the template, and the sources.
   Ask at most 2 short questions, and only if something essential is missing.
2. **Template.**
   - If the user uploaded a .pptx/.potx and wants it used as the template or design, run
     `register_template.py <file> --default --gallery`. Then look at the gallery's `contact_sheet` PNG to see
     each layout, and read `design_hint`:
     - `layout` mode means you fill the template layouts with `build_deck.py` (preferred).
     - `prototype` mode means the design lives in the sample slides. Follow [reference/custom-templates.md](reference/custom-templates.md).
   - Otherwise use a bundled template: `sititech-corporate` (default), `sititech-dark` or `sititech-light`.
3. **Read the catalog once**: `catalog.py --template <id>`. Use only its layout ids and field names, and respect `max_chars` / `max_bullets`.
4. **Ingest sources.**
   - Excel/CSV: run `excel_to_charts.py`. Reuse `suggested_chart`, `excel_charts[].spec` and `table` directly,
     and base the headline numbers on `stats`.
   - Other docs: `extract.py`.
   - Images and screenshots: use the file path in an image value.
   - **Never invent numbers, names, dates or quotes.** If data is missing, use a visible placeholder like `[Q3 churn]` and tell the user which slides need data.
5. **Storyline first.** Propose an outline: the deck title plus one line per slide with the layout id and its action title.
   Wait for confirmation, unless the user asked you to build immediately or already gave the structure.
   Apply [reference/l1-standards.md](reference/l1-standards.md).
6. **Write the plan** to a file such as `/home/claude/plan.json` ([reference/plan-schema.md](reference/plan-schema.md)). Then run
   `build_deck.py /home/claude/plan.json --out /mnt/user-data/outputs/<Name>.pptx --preview`.
   - `status: "fix"`: correct **every** listed error, then resend the **full** plan. Fix it yourself by shortening, splitting or changing the layout.
     Do not ask the user. Make at most 3 attempts.
   - `status: "ok"`: read `review.findings` and fix the ones that matter (action titles, missing sources, text walls).
7. **Visual QA.** Look at `preview.contact_sheet`, and at individual slides where needed. Check for overflow, crowding, unreadable
   charts and badly fitting images. Rebuild once if needed. If previews are unavailable, say that you could not render them.
8. **Reply briefly** with the file link, one line per slide, any slides needing data, and warnings that matter to the user
   (for example "the combo chart on slide 6 is an image and cannot be edited"). Do not show raw JSON unless asked.

## Revisions and edits

- **Deck built by this skill** (in this chat or uploaded later): run `inspect_deck.py deck.pptx --plan-out plan.json`, change the plan,
  and rebuild. The layout and branding stay exactly the same.
- **Any other deck**: run `inspect_deck.py` to get shape ids and names, then `edit_deck.py` ops such as `replace_text`, `set_text`, `update_chart`,
  `update_table`, `replace_image`, `add_slide` (using the deck's own layouts), `duplicate_slide`, `move_slide`, `delete_slides` or `set_notes`.
  See [reference/editing.md](reference/editing.md).
- **Rebrand** a deck onto a template: `inspect_deck.py` gives you the content. Map it to a new plan on the target template, then build.

## Content rules (always)

- The catalog `rules` override the defaults here. One message per slide. Titles are **action titles**: full-sentence
  takeaways ("EMEA drove 70% of Q3 growth"), not labels ("EMEA").
- Numbers comparing categories or showing trends belong in a chart, not bullets. Prefer native charts. Use `kpis` for 2-4
  headline metrics and `steps` for processes, roadmaps and timelines. Tables are for exact look-up values.
  See [reference/charts-and-visuals.md](reference/charts-and-visuals.md).
- Every chart or table with business data needs a `source`. Put detail in speaker `notes`, not on the slide.
- Use at most 5 bullets and about 12 words per bullet, with no ending periods. Start with a title slide, put the executive summary at slide 2 when
  the deck has 6+ slides, add section dividers when it has more than 12 slides, and end with next steps or a closing slide.
