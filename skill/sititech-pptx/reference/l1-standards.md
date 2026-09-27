# L1 (executive / board-level) presentation standards

An L1 deck is read by C-level executives, a board or a steering committee. They have little time, and they make decisions from it.

## Storyline

1. **Lead with the answer (pyramid principle).** Slide 2 is the executive summary: the recommendation or key message
   plus 3-4 supporting points, often shown as `kpis` or a short bullet list.
2. **SCQA framing** for the opening: Situation, Complication, Question, Answer.
3. **Horizontal logic.** Reading only the slide titles, in order, must tell the whole story. Check this before building.
4. **Vertical logic.** Everything on a slide supports that slide's title. Remove anything that doesn't.
5. **End with a clear ask**: decisions needed, next steps, owners and dates.
6. Aim for 8-12 slides. Move detail to an appendix section, after a section divider.

## Slide titles

- Write action titles: a full sentence that states the "so what". Use a number where possible.
  - Good: "Q3 revenue grew 11%, driven by EMEA enterprise deals"
  - Bad: "Q3 revenue", "Regional overview", "Update"
- Keep titles to 1-2 lines and within the catalog `max_chars`. Use no ending period.
- Use one message per slide. If the title needs "and", consider splitting the slide.

## Visual density

- Aim for at least 50% of content slides with a visual (chart, table, kpis, steps, image).
- Never put 3 text-only slides in a row.
- Use at most 5 bullets per slide and about 12 words per bullet, in parallel grammar, with no full stops.
- Numbers belong in charts or KPI cards. If a slide has 4+ numbers in bullets, turn it into a chart.

## Charts

- Match the chart type to the message:
  - trend: line (column for 6 or fewer periods)
  - ranking: bar, sorted
  - composition: stacked, or doughnut when there are 6 or fewer parts
  - bridge (from X to Y): waterfall
  - correlation: scatter
- Highlight what matters. Say it in the title, keep series to 1-3, label the data instead of relying on an axis, and use no 3D.
- Use consistent units and number formats throughout the deck. Scale large values (`$#,##0.0,,"M"`).
- Always include a `source` (file, system, date).

## Tables

- Use tables only for values people look up. Keep them to 15 rows or fewer and 8 columns or fewer.
- Highlight the key row. Use `total_row` for totals. Right-align numbers (this is automatic).

## Language

- Be specific and quantified ("cut onboarding from 14 to 6 days"). Avoid filler ("leverage synergies").
- Use active voice and plain English. Define acronyms once in the notes.
- Put talking points and backup detail in `notes`, not on the slide.

## Final checklist before replying

- [ ] Slide 2 answers the question. The titles alone tell the story.
- [ ] Every number traces back to user data. Missing data is shown as `[placeholder]` and reported.
- [ ] Every chart and table has a source. There are no walls of text. No slide overflows (checked in the preview).
- [ ] The deck ends with decisions or next steps.
