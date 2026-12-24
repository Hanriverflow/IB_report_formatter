# Architecture

Read before you add a module, an element type or a feature, or when you need to know what a module is for.

## Modules

| Module | Responsibility |
|---|---|
| `document_model.py` | Shared data classes and enums; re-exported by `md_parser` for compatibility |
| `document_profiles.py` | Seven profiles, immutable options, YAML validation, table semantics, themes |
| `render_styles.py` | Immutable style values and render-scoped ContextVar |
| `md_parser.py` | Profile-aware Markdown parsing: `MarkdownParser`, file and stream reading, `parse_markdown_file`; re-exports the parsing names below and the document model |
| `md_parse_text.py` | Inline text runs (`TextParser`), local link targets, term-variable substitution |
| `md_parse_frontmatter.py` | YAML frontmatter and metadata inferred from the body |
| `md_parse_tables.py` | Pipe tables and table span resolution |
| `md_parse_html_tables.py` | HTML tables from converter output |
| `md_parse_blocks.py` | Code fences, footnotes, LaTeX blocks, Base64 images |
| `ib_renderer.py` | One composition path for all callers (`IBDocumentRenderer`), cover and disclaimer, `_metadata_text`; re-exports the element renderers below |
| `ib_render_fonts.py` | Run font styling, the document's default fonts and the raster font choice (`FontStyler`, `FontPolicy`) |
| `ib_render_document_style.py` | Document styles, table styles, generator signature |
| `ib_render_footnotes.py` | Native footnotes and local link rebasing before save |
| `ib_render_media.py` | Images, charts, LaTeX equations |
| `ib_render_text.py` | Inline text runs (`TextRenderer`) |
| `ib_render_blocks.py` | TOC, headings, paragraphs, lists, callouts |
| `ib_render_tables.py` | Tables in every profile (`TableRenderer`) |
| `office_layout.py` | Letter/report/minutes metadata and native Korean numbering |
| `term_sheet.py` | House texts and term-sheet composition; must not import `ib_renderer` |
| `ooxml_order.py` | Schema-ordered insertion for hand-built tblPr/tcPr/pPr/rPr and settings children |
| `input_safety.py` | Allowed asset folders, input limits, the six rejection codes and the rejection exception types |
| `term_variables.py` | Term variables, content-control tags and snapshots |
| `numeric_checks.py` | `checks:` relations, table `schedule` arithmetic and the sums of rows listed in `total_rows` (runner's result only); reads displayed amounts, reports only |
| `docx_audit.py` | Structural diagnostics, not reverse conversion or visual QA |
| `content_checks.py` | Content checks listed only in the runner's result (unresolved markers, office-letter notation, defined short names, changes from an earlier DOCX, locked wording, declared term groups and required items, fonts, registration numbers); reads the saved DOCX as Word shows it and never changes `ok` |
| `prose_checks.py` | Genre-neutral prose points listed only in the runner's result (`prose_style`); advice that never changes `ok` |
| `md_to_word.py` | CLI, file/batch conversion and safe save |
| `converters.py` | Registry with Markdown input and DOCX output only |
| `md_formatter.py`, `deep_md_cleaner.py` | Optional input cleanup |
| `converted_md_cleaner.py` | Opt-in MD→MD cleanup of HWP/Word-converted term sheets (`--converted-term-sheet`); reports every change |
| `delivery_review.py` | `delivery_readiness`: counts of the runner's existing checks, shared with the portable converter; never an approval, never an excerpt |
| `review_screen.py` | Offline HTML review screen of those counts; must stay importable without python-docx (the runner imports it before it reports a missing dependency) |
| `report_notices.py` | Institution notices and the optional report house design (IB reports and memos only) |
| `report_layout.py`, `report_pair.py` | Decision memo layout advice and blocks; the opt-in chart beside its table (`paired_table`) |
| `data_spec.py`, `data_units.py`, `data_excel.py`, `data_metrics.py`, `data_evidence.py`, `data_draft.py` | Data-backed memo (R8–R14): path-free brief, exact unit conversion, bound numeric XLSX cells, closed calculations, internal source ledger, ordinary Markdown for the strict runner |
| `revision_inputs.py`, `revision_sources.py`, `revision_scope.py`, `revision_tables.py`, `revision_charts.py`, `revision_pages.py`, `revision_history.py`, `revision_review.py` | Revision review (R15–R20): reads two supplied renders and their evidence only; inputs bound by hash, source impact, protected scope, table and chart changes, Word page signals, numbered history |
| `reviewed_copy.py` | Copies only the reviewed external DOCX and its Word-exported PDF after every binding check (R26); renders and sends nothing |
| `chart_renderer.py` | Chart specification validation and the classic chart drawing (unchanged since before E10) |
| `chart_render_standard.py` | IB/consulting chart drawing (`chart_style: standard`) and grayscale tone choice |
| `diagram_renderer.py` | Existing diagram rendering |
| `cli_utils.py`, `stream_utils.py` | Shared I/O helpers |

The `md_parse_*.py` and `ib_render_*.py` files are internal. Import from `md_parser` and `ib_renderer`, which re-export every name as before. A split file does not import its original module at module level, and logs under the original module's logger name; `tests/test_module_layout.py` checks the layout.

## Converter registry

```python
from converters import get_default_registry

registry = get_default_registry()
model = registry.convert("report.md", profile="business-report")
saved = registry.convert(model, output_format="docx", output_path="out.docx", strict=True)
```

Only `MarkdownInputConverter` and `DocxOutputConverter` are built in.

## Adding New Element Types

1. Add to `ElementType` enum in `document_model.py`
2. Create dataclass for the element data
3. Add parsing logic in `MarkdownParser._parse_elements()` (`md_parser.py`); a block scanner goes in `md_parse_blocks.py`
4. Add rendering logic in the matching `ib_render_*.py` file (create Renderer class; block elements go in `ib_render_blocks.py`) and re-export it from `ib_renderer.py` as `Name as Name`
5. Register in `IBDocumentRenderer._render_element()` (`ib_renderer.py`)

## Supported Features

### Images
- **Base64 embedded images**: Automatically decoded and inserted
- **File path images**: Local files inside the allowed folders are inserted if found; percent-encoded paths (`a%20b.png`) are tried decoded
- **Inline images**: In text and table cells, fitted to the cell width
- **Alt text**: The description becomes the picture's alt text; an image without one gets a warning (never a rejection)
- **Photo location**: a photo whose file holds EXIF GPS coordinates gets a warning (never a rejection); the picture is stored as given
- **Fallback**: Placeholder text if image cannot be loaded (strict mode rejects it)

### LaTeX Equations
- **Block equations**: `$$ E = mc^2 $$` rendered as centered images
- **Inline equations**: `$x^2$` detected within paragraphs
- **Requires**: `matplotlib` (installed by default; plain-text fallback if unavailable)

### Tables
- **Financial tables**: Automatic thousand separator formatting
- **Negative numbers**: Red color, parentheses support
- **Sensitivity tables**: Explicit-coordinate base case highlighting only
- **Totals and subtotals**: rules and bold on listed body rows only (`total_rows`, `subtotal_rows`)
- **Negative style**: optional per financial table (`negative: paren|minus|triangle`; turns off only the automatic red); default red as written
- **Risk matrices**: Color-coded risk levels
- **HTML tables** (converter output): `colspan`/`rowspan` become span markers; rows the header spans cover stay header rows
- **Header rows**: table spec `header_rows` draws, merges and repeats several header rows in every profile
- **Dates**: a column holding a spaced date (`2026. 12. 31.`) or a period of two is widened when it would split it, if the section has the room

### Callout Boxes
- **Executive Summary / 요약**: Navy background, white text
- **Key Insight / 시사점**: Blue accent border
- **Warning / 주의**: Orange accent
- **Note / 참고**: Gray accent

### Headers & Footers
- Company name in header
- CONFIDENTIAL mark only when configured (IB defaults)
- Page numbers (Page X of Y for IB, X / Y for general documents)
