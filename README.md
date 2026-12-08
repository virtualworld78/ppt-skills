# ppt-skills: Sititech PowerPoint skill for Claude.ai / Claude Desktop

An Agent Skill (`sititech-pptx`) that lets Claude build and edit **executive-grade (L1) PowerPoint decks** in the
Claude.ai code-execution sandbox. There is no server to host. It started as an MCP server. The deterministic
validator, renderer, charts and tables engine was kept, and the MCP/HTTP layer was replaced by CLI scripts that Claude runs.

## Capabilities

| Capability | How |
|---|---|
| On-brand decks from a JSON slide plan | `build_deck.py`: validates against the template catalog, renders into real layouts/placeholders |
| **Customer templates** (.pptx/.potx/.pptm/.potm, or a sample deck) | `register_template.py`: catalog from all masters/layouts, theme palette + fonts, dark-layout detection, free areas under titles, layout gallery preview |
| Designed sample decks (design lives in slides, not layouts) | "Prototype mode": `inspect_deck.py` + `edit_deck.py` duplicate/re-text slides while keeping the formatting |
| **Excel to charts** | `excel_to_charts.py`: detects data blocks, suggests the right chart (trend/ranking/share/bridge), scales number formats, computes stats for action titles, and converts charts that already exist in the workbook into native specs |
| Native, editable charts | column, bar, stacked, stacked100, line, area, pie, doughnut, scatter, bubble, waterfall (data embedded as Excel) |
| Executive visuals | KPI cards (`kpis`) and process chevrons / timelines (`steps`), drawn as native shapes in theme colors |
| L1 review | `review` in the build output: action titles, sourcing, visual density, text walls, storyline checks, placeholders needing data |
| Visual QA | `preview.py`: LibreOffice to PDF to PNG plus a contact sheet (PowerPoint COM fallback on Windows) |
| Revise / edit any deck | embedded plan (Custom XML part) for exact rebuilds; `edit_deck.py` ops for any other deck |
| Attachments | `extract.py`: PDF, DOCX, XLSX, PPTX, CSV, HTML, EML, ZIP, legacy .doc/.xls/.ppt via LibreOffice |

## Layout

```
ppt-skills/
├── skill/sititech-pptx/        <- the skill (this folder is zipped)
│   ├── SKILL.md                workflow + rules Claude follows
│   ├── reference/              plan schema, L1 standards, charts & visuals, custom templates, editing
│   ├── scripts/                CLIs (JSON in/out) + pptx_core/ engine
│   └── templates/              sititech-corporate (default), sititech-dark, sititech-light, _shared_assets
├── tests/                      pytest suite (+ fixtures: plans, sample image)
├── tools/                      package_skill.py/.ps1, dev_e2e.py, make_customer_templates.py, make_sample_excel.py
└── dist/sititech-pptx.zip      upload artifact
```

## Install in Claude.ai / Claude Desktop

1. Build the ZIP: `.\tools\package_skill.ps1` (or `python tools/package_skill.py`). It validates `SKILL.md`, runs the
   tests and writes `dist/sititech-pptx.zip`.
2. In Claude, open **Settings → Capabilities**:
   - Turn on **Code execution and file creation**.
   - Under **Skills**, choose **Upload skill** and select `dist/sititech-pptx.zip`.
   - Make sure the skill is toggled on.
   - On Team/Enterprise plans an owner may need to allow skills first. Org-wide provisioning is also possible there.
3. Optional: turn off Anthropic's built-in PowerPoint skill if you always want Sititech branding. Otherwise the
   description of this skill already makes Claude prefer it for decks.
4. To update, rebuild the ZIP and upload it again, replacing the old version.

The skill writes into `/home/claude/.sititech-pptx` (registered templates, catalogs, previews) and saves decks to
`/mnt/user-data/outputs`, so they appear as downloadable files in the chat.

### Example prompts

- "Create a 10-slide Q3 business review for the leadership team from the attached Excel."
- "Here is our company template (attached .potx). Build a board update on the attached project report using it."
- "Make this deck (attached) L1-ready: action titles, an executive summary, charts instead of number bullets."
- "In the attached deck, update slide 4's chart with the new numbers and change FY25 to FY26 everywhere."
- "Use the dark template and turn these 4 dashboard screenshots into a steering-committee deck."

## Development

```powershell
py -3.12 -m venv .venv
.venv\Scripts\pip install python-pptx==1.0.2 pydantic pillow matplotlib openpyxl pypdfium2 pytest ruff pywin32
.venv\Scripts\python -m pytest            # set RUN_PREVIEW=1 to include preview rendering
.venv\Scripts\ruff check . ; .venv\Scripts\ruff format --check .
.venv\Scripts\python tools\dev_e2e.py     # registers fixture customer templates, builds decks + previews into .work/ and output/
```

Run a script locally the same way Claude does:

```powershell
cd skill\sititech-pptx\scripts
..\..\..\.venv\Scripts\python build_deck.py ..\..\..\tests\fixtures\sample_plan.json --out ..\..\..\output\sample.pptx --preview
```

Environment overrides: `SITITECH_PPTX_WORK` (workspace), `SITITECH_PPTX_OUTPUT` (output folder),
`SITITECH_PPTX_DEFAULT` (default template id), `SOFFICE` (LibreOffice path).

## Sandbox requirements

The scripts need python-pptx, pydantic 2, Pillow, lxml and matplotlib (plus openpyxl for Excel). All of these are normally present in the
Claude.ai sandbox. `check_env.py` reports anything that is missing, along with the pip command to install it. Previews need LibreOffice
(`soffice`) and use `pdftoppm` or `pypdfium2`. Without them the skill still builds decks and skips visual QA.

## Differences from the original MCP server

- There are no HTTP, MCP, auth, signed URLs or TTL cleanup. Files are delivered directly in the chat.
- `add_image` / `capture_screenshot` are replaced by local file paths. Web screenshots are not supported, so users attach them.
- New: customer template registration (multi-master, dark flags, free areas, gallery), prototype mode, Excel analysis
  and chart conversion, KPI/steps components, L1 review, embedded plans, editing ops, and chart polish (decluttered axes,
  semantic waterfall colors, bar rankings top-down, scaled number formats).
- `layout_index` in catalogs is a flat index over the layouts of **all** slide masters. It is unchanged for single-master templates.

## Known limitations

- Enforcement is instruction-based: SKILL.md tells Claude to always use the scripts. Claude can still ignore them, so review the output.
- SmartArt and OLE objects are copied as-is by `duplicate_slide`, and their text cannot be edited.
- Image charts (combo, heatmap, gantt) are pictures. Everything else is native.
- Text overflow is prevented by estimated character limits plus preview QA. PowerPoint autofit is not simulated.

## License

MIT. See [LICENSE](LICENSE).
