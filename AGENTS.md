# AGENTS.md - IB Report Formatter

> Markdown → Word engine for IB reports and Korean business documents.

## Codex document-authoring workflow

For requests to **write or revise a document from source material**, the source-project workflow uses `.agents/skills/ib-document/SKILL.md` (`$ib-document`). Installed Claude Code/Codex plugin work instead uses `skills/setup/SKILL.md` and `skills/ib-document/SKILL.md`, calling `scripts/plugin_runtime.py` to keep dependencies and outputs outside the plugin; see `docs/plugin-guide.md`. Both workflows remain supported. The host supplies the LLM and orchestration; this repository remains the deterministic MD→DOCX tool. Read the applicable skill by path if automatic discovery is unavailable. This routing does not apply to ordinary engine development.

The source-project workflow records source facts and unresolved conditions, drafts profile-aware Markdown/YAML, runs `scripts/agent_render.py` in strict mode, and reviews diagnostics with at most two repair revisions. Keep real source/house/output files outside the repository. Never change source facts or remove checks merely to obtain a passing render. Source review, structural audit and actual visual review are separate statuses. Both skill files open with the same "Choose the procedure" table (author from source, convert only, revise part of a draft, check only, each with what not to do), the order of precedence, "Revise part of a draft" (the runner's `--previous-docx` and `--locked-text`), "Declared checks" (`--document-checks`) and a four-list "Handoff note"; `tests/test_skill_procedures.py` keeps the two files alike and every option, result entry and warning they name real, so change both files together. Beginner instructions: `docs/codex-start.html`.

## Product boundary

Word→MD development is deliberately retired by the project owner. Do not restore the inverse CLI/parser/renderer/OMML converter or roundtrip audit as a roadmap item. Use external projects for reverse conversion. Historical source: `d819bbb` / `codex/archive-word-to-md-d819bbb`.

Current plan: `docs/implementation-plan-20260914.md`. Verification: `docs/verification-20260914.md`. Older bidirectional plans are historical, not active requirements.

Production-quality follow-up: `docs/improvement-plan-20260915.md` and `docs/verification-20260915.md`.

Next-step research roadmap (owner decisions D1–D5 and candidate work E1–E17; not active requirements until approved): `docs/improvement-roadmap-20260929.md`.
Input-loss, save-safety and performance hardening: `docs/verification-20260929.md`.
Term-sheet profile and term variables: design `docs/term-sheet-design-20260929.md`, plan `docs/term-sheet-plan-20260929.md` (§2 decisions override the design), verification `docs/verification-term-sheet-20260929.md`.
Asset path restriction, input limits, Word schema gate, snapshot and property tests (roadmap E1–E3): verification `docs/verification-20261110.md`.
IB table rules (roadmap E6: totals/subtotal rows, per-table negative style, owner decision D4): verification `docs/verification-ib-table-rules-20261114.md`.
Document properties and DRAFT watermark (roadmap E8): verification `docs/verification-document-properties-20261114.md`.
Office-letter precision (roadmap E7: attachments, `이하 빈칸`, item symbols): verification `docs/verification-office-letter-20261114.md`.
Table and figure numbers and cross-references (roadmap E5): verification `docs/verification-captions-crossrefs-20261114.md`.
Alt-text warnings (roadmap E9, alt text only; no colour-contrast check): verification `docs/verification-alt-text-warning-20261114.md`.
A footnote referenced more than once (Word could not open the document): verification `docs/verification-footnote-rereference-20261114.md`.
IB/consulting chart style (roadmap E10): verification `docs/verification-charts-20261114.md`.
Converted-document fixes (financial date headers, inline `<sup>`/`<sub>`, stand-in `image` captions, converter banner and covers in `--converted-term-sheet`): verification `docs/verification-converted-realcase-20261208.md`.
Review of the hangeul-gosu HWPX project (candidate content checks H1–H15 and owner decisions HD1–HD7; §10 is the 2026-12-10 re-review of gosu 3.8.0 with the owner's work order; an item is an active requirement only once its turn in that order starts; §10.6 records what was done on 2026-12-10 and what waits for an owner decision: H7–H9; H11 followed once HD7 was decided): `docs/hangeul-gosu-review-20261208.md`.
Unresolved markers in the runner's result (hangeul-gosu H1): verification `docs/verification-unresolved-markers-20261209.md`.
Office-letter notation and defined short names in the runner's result (hangeul-gosu H3, H4; owner decisions HD1–HD5 of 2026-12-09): verification `docs/verification-content-checks-20261209.md`.
Totals rows compared with the rows above them in the runner's result (owner decision HD2): verification `docs/verification-table-totals-20261210.md`.
Room for spaced dates in table columns (hangeul-gosu H2, owner decision HD1): verification `docs/verification-date-widths-20261210.md`.
Warning for photos that hold where they were taken (hangeul-gosu H10, owner decision HD6): verification `docs/verification-photo-location-20261210.md`.
Changes between two renders and locked wording in the runner's result (hangeul-gosu H6): verification `docs/verification-revision-checks-20261210.md`.
Authoring skills' procedure for each kind of request and handoff note (hangeul-gosu H14): verification `docs/verification-skill-procedures-20261210.md`.
Declared term groups and required items in the runner's result (hangeul-gosu H12, H13): verification `docs/verification-declared-checks-20261210.md`.
Genre-neutral prose points in the runner's result (hangeul-gosu H5, owner decision HD5): verification `docs/verification-prose-style-20261210.md`.
Fonts a document names, in the runner's result (hangeul-gosu H15): verification `docs/verification-fonts-used-20261210.md`.
Resident registration numbers in the runner's result (hangeul-gosu H11, owner decision HD7): verification `docs/verification-identifier-shapes-20261210.md`.
Page-break separators, short tables kept on one page, upright figure captions, `참고`/`NOTE` callouts without an icon (owner's commit of 2026-11-25): verification `docs/verification-pagination-20261210.md`.
Candidate work after the hangeul-gosu order (P1–P13 and owner decisions HD8–HD10; P1–P3 were done on 2026-12-10, the rest is not an active requirement until approved): `docs/improvement-plan-20261210.md`.
Whole-project review of 2026-12-20 (fixes F1–F11 on `claude/review-20261220`; candidates Q1–Q11 and owner decisions HD11–HD16 are not active requirements until approved): `docs/improvement-plan-20261220.md`, verification `docs/verification-review-20261220.md`. Plain text accepted for a data memo (`report_layout._line`, a brief's source names) enters the draft through `report_layout.literal`, except the title heading, which must equal the title to be dropped; a cell inside the `ref` range of an array formula or data table is a formula cell, a shared formula's `ref` is not read (`data_excel._formula_ranges`); `revision_scope.body` counts every shown paragraph under a body block; a document names `STYLE.KOREAN_FONT` on every host.
Word pages read on macOS, font slots, check quality P6–P10 and ordinary Markdown in a report (2026-12-20): verification `docs/verification-word-pages-20261220.md`. Its owner decisions HD17–HD30 and candidates W1–W16 (page size, English fixed wording, table widths, term-sheet page breaks, where term values apply, the legacy numbered-heading rule) are not active requirements until approved. Check pages on a Mac with `scripts/word_visual_qa_mac.py`.
First pre-delivery safeguards R1–R7 (including P4, P5 and P12; later roadmap items remain proposals): `docs/verification-delivery-20261219.md`. These rules supersede the prior totals allowance below: an explicit `money` role uses `rounded` unless `total_tolerance` is specified; other roles default to `legacy`. Declared amount totals that cannot be read are reported, including beside valid columns. Never mix currencies or infer total rows. Untagged copies must store neither `ibrep.term.*` nor `ibrep.checks`; keep pre-save checks. `delivery_readiness` is separate from `ok` and never an approval. Do not put excerpts in the summary or send the result JSON. `report_notices.py` applies only to IB reports/memos; `delivery_review.py` shares checks with the portable converter.

Data-backed IB memos R8–R14: [usage](docs/data-report.md), [verification](docs/verification-data-20261219.md). `scripts/data_report.py` and plugin `data-report` prepare ordinary Markdown before calling the existing strict runner. No workbook path in the brief or Markdown, no spreadsheet execution. Only caller-supplied XLSX numeric cells; cached formulas are comparison-only. Keep the typed source ledger and cell locations out of the DOCX. A source change requires a new run, not an edit of a static chart.

Revision review R15–R20: [usage](docs/revision-review.md), [verification](docs/verification-revision-20261219.md). `scripts/review_revision.py` and plugin `review` only read supplied renders. Keep the runner's original text diff unchanged. Do not read paths from evidence JSON; bind source and output hashes, compare numeric chart data only with both exact drafts, and keep missing checks explicit. Versioned review details stay internal and outside Word. Page signals are not a visual pass.

Decision memo layouts and local release R21–R26: [usage](docs/practical-report.md), [verification](docs/verification-practical-20261220.md). Keep the optional report house design scoped, paired charts in their original ordered table, and all review screens offline and internal. `reviewed-copy` must require an operator-confirmed manifest hash, the original external render and exact Word-exported PDF, not a newly rendered copy. Never send files. Use `scripts/practice_cases.py` outside the checkout for the fictional trials.

## Quick reference

```sh
uv sync --extra dev
uv run ruff check .
uv run ruff format --check .
uv run mypy .
uv run md-to-word input.md output.docx --strict
uv run md-to-word input.md output.docx --profile plain
uv run md-to-word samples/profiles/office-letter.md letter.docx --strict
uv run md-to-word --list-profiles
uv run md-to-word samples/profiles --batch
uv run docx-audit letter.docx
uv run md_formatter.py input.md output.md
uv run md-format converted.md term-sheet.md --converted-term-sheet
uv run pytest tests/
uv build
```

Existing `md_to_word.py` and `ib-report` remain entry points. On Windows, use a fresh absolute pytest basetemp under the actual OS temp directory. Do not delete unrelated/unreadable legacy temp directories in the repository.

## Architecture

`Markdown → MarkdownParser → DocumentModel → IBDocumentRenderer → DOCX`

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

## Profiles and configuration

- Seven profiles: `ib-report` (legacy default), `ib-memo`, `plain`, `office-letter`, `business-report`, `meeting-minutes`, `term-sheet`.
- Keep real deal documents and real institution house files outside the repository; samples and tests use fictional names and freshly written boilerplate only.
- Explicit CLI/API options override YAML, then profile defaults. Pass profile to the parser as well as renderer when overriding.
- Four general profiles use A4, neutral metadata and native numbered lists with four-space nesting. They must not infer IB financial table semantics or promote short numbered text to headings.
- Converted-input heuristics (numbered-line headings, band tables, cover to frontmatter) live only in the explicit `--converted-term-sheet` MD→MD step, never in the parser's default path. That step changes only top-level blocks (never code, list or quote blocks, or HTML tables other than clean one-row bands), reports every moved, rewritten, removed or kept line, keeps unclear lines and existing frontmatter, and never infers `prepared_by`. It removes a converter's leading run of `[포맷: …]` banners (so a second pass changes nothing), and its `문서 구조:` outline only when every item (counted with repeats) is the text of a top-level one-line heading as the engine shows it (a closing `#` run included; a moved title is that text too) and no HTML comment follows; it blanks those lines so reports keep their input line numbers. HTML comments are found as the parser reads them (`MarkdownParser.comment_spans` and `comment_line_ranges`: never in code, after `\<` or in an inline code span, also when opened in a pipe row or an indented line); every line a comment touches joins one block, which runs on like the parser's paragraph when its last line shows text. In that block the rules read only what the parser shows (the line without its comments, `_Block.hidden`), on the indentation terms of a line without a comment: a chapter is its first shown line when the block starts up to three spaces in, as a heading line may (four spaces in it is an indented block), and the cover and numbered-line rules read it only when it starts at column 0 and shows one line: `## Title <!-- note -->` and `<!-- note --> ## Title` are chapters, a promoted numbered line keeps its comment after the new marker (`## 1. Title <!-- note -->`; a comment inside its text keeps the line, reported), and a moved or removed cover line leaves its comments in place (reported). Hidden text is never read or moved; any other comment block is kept whole. A date-only heading is the cover date only right after a one-line `Term Sheet` paragraph or heading; elsewhere it is a chapter. A numbered line (`1. Title`) is never a cover title and is reported once; without bold it becomes a chapter only before a table or exactly one image with a destination.
- Keep styles immutable and scoped. Do not replace a process-global style instance, capture theme-dependent values in default arguments, or cache styles across requests.
- Use one renderer per concurrent job. CLI/API/registry must share `IBDocumentRenderer.render`; do not reintroduce a second document assembler.
- Tables use ordered YAML specifications. Never guess a sensitivity table's base case: use explicit one-based body-row/column coordinates.
- Totals and subtotal rules (`total_rows`, `subtotal_rows`) apply only to the one-based body rows a spec lists, in every profile; never infer them from text such as `합계` or from `schedule.total`. A spec's `negative` style (`paren`, `minus`, `triangle`, `type: financial` only) changes how negative amounts look, never their digits or units; without it negatives keep their written form and red (owner decision D4, 2026-11-14). It reads a cell's whole text once and restyles only a cell that is exactly one negative amount; an amount split across differently formatted runs (bold, italic, superscript or subscript pieces; space-only runs and footnote markers before or after the amount, in any order and number, are not part of it and keep their own text, format and place) keeps its text and gets a rendering warning (`IBDocumentRenderer.warnings`, reset on every `render` call) that never rejects. An amount whose integer part has a leading zero is not restyled: it keeps the existing number formatting and the text of a table without the option, which drops those zeros in some forms (`-0001200`, `(0001.20)%`, `-00.5`); a split amount still warns; full-width digits are read as the formatting without the option reads them. Currency signs, a space after the sign or inside the parentheses, `-.5`, exponents, full-width parentheses, `USD`/`%p` suffixes, a footnote marker before the amount (a split amount after one still warns) and a wholly superscript amount are not restyled (`백만원`, `천원`, `bp` are). It turns off only the automatic red, which without the option covers an author-written colour (existing behaviour); with it author-written colours show, and link colours stay in both cases. Alignment, column kinds and widths are judged on the written text. Hand-built cell borders go through `TableStyler.set_cell_border` (schema-ordered `w:tcBorders`).
- An author image inserted without a description (empty or blank `alt_text`) gets one warning per picture from `ImageRenderer.warn_missing_description`: `IBDocumentRenderer.warnings` and the log, with the last name of the file actually loaded (or `embedded image`; never recomputed from the destination as written, which can hold a percent-encoded folder path) and the picture's Word name (`Picture N`), never a folder path or image data. It never rejects and writes nothing to the document. Pictures the engine draws (equations, diagrams, logos) have no description an author can write and are not warned at render time; charts always carry their title or `Chart N`. `docx-audit` warns (never an issue) for every picture in the main body without alt text, whoever drew it, except pictures Word marks as decorative and deleted ones; of each `mc:AlternateContent` only the first `mc:Choice` (or the `mc:Fallback` without one) is read. `scripts/agent_render.py` lists the renderer's warnings as `render_warnings` through the DOCX output converter's `render_warnings` list; they never change `ok`.
- An author image whose stored file holds where it was taken (an EXIF GPS directory with a latitude or a longitude; hangeul-gosu H10) gets one warning per picture from `ImageRenderer.warn_photo_location`, called beside `warn_missing_description` in the block and inline image paths: `IBDocumentRenderer.warnings`, the log and the runner's `render_warnings`, with the same naming as the alt-text warning. The message never holds the coordinates, the device or a folder path. It never rejects and never changes the document or the stored picture: removing the data on insertion is a separate owner decision (HD6, 2026-12-10: warn first), so do not strip or re-encode images. `holds_photo_location` reads the bytes python-docx stored (JPEG `Exif` APP1 segments before the picture data, PNG `eXIf` chunks, a TIFF file's first directory), no pixel data and no Pillow, in linear time, and returns False for a file not laid out as its format says; `tests/test_photo_location.py` builds its pictures by hand and checks them with Pillow's reader. Not reported: XMP-only location, a GPS directory with only a version, hemisphere letters or an altitude, the term-sheet house logo, pictures the engine draws. Record: `docs/verification-photo-location-20261210.md`.
- `scripts/agent_render.py` lists the unresolved markers a reader sees in the saved DOCX as `unresolved_markers` (`content_checks.unresolved_markers`; hangeul-gosu H1): `[확인 필요: …]` (also `[… 확인 필요]`), `[… 확인]` and runs of two or more `○`, each with its part, the last body heading before it and its context. Text is read as Word shows it, so escaped and emphasised markers count (owner decision 2026-12-09); conjoining Hangul jamo are read composed, as Word draws them, also across runs (other characters stay as written), and a marker in full-width brackets (`［확인 필요: …］`) counts and is given as shown. Code panels are found by the renderer's `_ibrep_CODE_BLOCK_` bookmark, never by font; inline code is a run in the first code panel's font (else the default `CODE_FONT`) unless a style of the document uses that font. Field instructions, table-of-contents results, hidden, deleted and moved-away text, the unread `mc:AlternateContent` branch, alt text and pictures are not read, and a footnote referenced again (a `NOTEREF` result) reads as a note mark (U+FFFC) like its first reference; header and footer markers with the same text are listed once. It never changes `ok`, the status or the document, and `docx-audit`'s report does not include it: content checks go in the runner's result only (owner decision HD3, 2026-12-09), and markers are not coloured (HD4).
- The runner also lists `office_notation` (office-letter profile only, after any `--profile` override; hangeul-gosu H3) and `abbreviation_reuse` (every profile; H4) from `content_checks`, read from the same shown main-body text without footnote marks (a note's later references, `NOTEREF` results, too), pictures (U+FFFC) and characters Word shows as nothing (zero-width spaces and joiners, direction marks), code excluded; neither changes `ok`, the status or the document. Each check runs on its own: one that raises is recorded in `content_check_errors` (`check`, `code`, `message`), its list stays empty and `ok` is unchanged. Both run in time linear in the text: a run's properties are read once however many children it has, each code panel is found once, no backtracking regex (possessive runs), each definition reads only the text after the previous one, and reuses are found through one tree of the names' characters, each place read a bounded length; `tests/test_content_checks.py` times long inputs. `office_notation` gives each finding's rule, text, expected form (or null) and reason: a date in digits not in the 편람 form `2026. 3. 2.` (a digit of any script reads as its ASCII digit and a full-width mark other than `～` as its ASCII mark, `２０２６．３．２．`; one period without spaces, `2025.12`, is a decimal; a period followed by a digit continues a number; a last number without its period is a month or day only before the end, a space, a mark other than `/` or a listed particle and not before a counted list or range, a larger number with its counter (perhaps with `분`, `별` or `용`) at the end of a word or before a particle or the copula (`2026. 3·4분기`, `2026. 1, 2학기`, `2026. 3·4분기별`, `2026. 2·3차년도인`; `2026. 12. 10, 2차` and `2026. 12. 10, 2회의실` are dates), so `2025. 3/4분기` and `2026. 10. 2주차` are no date; a no-break space counts as a space), the year-less second date of a period (`2026.3.2.~12.31.`), a date spelled with 년·월·일 (also without the year or day, and before a time or a number of days; a range of days, `12월 1~10일`, is not read) only when the same letter also writes a date in digits (the regulation binds only administrative bodies), a tilde spaced on either side after the end of a date the date rule reads (`2026.3.2 ~`) or of a month and day written `3. 2.` or before a weekday (with or without its weekday, `(월요일)` and a space before it included; not `1. ~ 3.` or `3.2. ~ 4.1.`) or after `HH:MM`, a time with `오전`/`오후`/AM/PM/`P.M.` (also `P.M`, `p. m.`; a spaced `시` may take a particle, `오후 2 시에`; `반` is 30 minutes unless Hangul other than a particle or the copula with their endings follows: `반까지만`, `반입니다`, `반이오니`, `반이었습니다` are half past, `반드시`, `반입 예정` are not) or a one-digit hour (24-hour `HH:MM`; beside a half-day word it has no expected form except as the end of a range from one, which is the first clock time not before its start, none when it would end the next day; a 10 or 11 hour ending such a range is listed only when that form differs, `오후 7:00~10:00` → 22:00; `1:25,000` is a scale; `PM10`, `PM2.5` and `AM/PM` are no time and no half-day word, nor is a Latin half-day word run straight into two digits or a decimal, `PM10 시도`), an amount after `금` or `일금` (any size, in groups with 만/억/조, each of numbers with 십/백/천: `금 1억 2천5백만원`; the `일` of `1일 금` is not part of it) without its Hangul reading in parentheses or whose reading's value differs (read digit by digit, `일` included; a reading is a word of its own, `(오만원권 1매)` is none; one that cannot be told differs; one of another value followed by more words, `(이천원 인상분 포함)`, is a note, so the amount has no reading; the expected form groups digits and has no space; more than 20 places, zero or units that do not descend or overlap have none; `금` after a weekday list such as `월~금` is Friday), and a paragraph starting `첨부`/`별첨` with an optional `※` and number and a colon (attachments belong in `attachments:`). The 편람 rules are written anew; no hangeul-gosu code is copied. `abbreviation_reuse` reads `(이하 “X”)` with a quoted short name (`“”`, `""`, `‘’`, `''`, `「」`, `『』`; `(이하 같다)` defines nothing), with an optional lead-in ending in `에서`/`하여` (`이하 본 계약에서 “X”`), text of at most 80 characters (its parentheses included, not nested) and a comma before `이하` (`서울특별시 소재, 이하 “X”`), several short names (the first is given) and a closed list of verb forms after the quote (`라 한다`, `로 한다`, `라 합니다`, `라 약칭한다`, an optional period); anything else after the quote defines nothing, nor does a short name for several items (`총칭하여`, `개별적으로`). The first definition of a name wins. A long name ending in a closing quote or `」` is the text inside its pair (`「…에 관한 법률」`). Otherwise it is the words before the `(` back to the line start, a closing mark, an article title (`제2조(차주)`, `제○○조(대주)`), a quoted term (`“시공사”란`), a list glyph, a stop word (`각`, `각각`, `즉`, `단`, `다만`, `한편`, …), a connective (`따라`, `위하여`, …), the last word of a date (`12월 10일`, `2026년 12월`; a duration such as `90일`, a lone year and a dated document's `10일자` are part of the name), a clause comma (`이 경우,`, `지급하고,`) or a word ending in a particle; a Latin name keeps its `Co., Ltd.` and Latin words in parentheses (`Holdings (Hong Kong) Limited`), and a party's role before the name (`위탁자 가나다개발 주식회사`, also after `겸` or `및`: `위탁자 겸 수익자 가나다개발 주식회사`) ends it unless one word that names no organisation follows (`시행사 대표이사` is the name). Right after another definition a joining word (`와`/`과`, `및`, `또는`, a comma) starts the name for certain, any other particle starts it as a particle does, and with no word between (`(이하 “X”) 소유 토지`) no name is read. A one-word name that follows a particle, stop word, connective, date or clause comma must name an organisation (it ends in `은행`, `증권`, `캐피탈`, … and is no common noun such as `수익증권`, `유동화증권`, `거래은행` or `자금관리은행`): `다음 각 호의 금액` and `(이하 “X”)는 토지` are not read. No name is read after a conjunction (`및`, `또는`, `및/또는`, `등`) other than one right after a definition, a word ending in `와`/`과`, a list comma, a quoted phrase (`“가나다 타워” 신축사업`) or a word such as `관한`; nor one of more than six words or 60 characters (spaces not counted), holding `이하`, `○○` or an unclosed parenthesis, starting with a demonstrative or relational noun (`그`, `해당`, `소재`, `소유`), of a legal form alone (`주식회사`, `Pte. Ltd.`) or a date, amount or period, also with its reading (`2026. 12. 10.(목)`, `USD 50,000,000`, `금5,000원(금오천원)`, any amount `office_notation` reads such as `금 1억 2천5백만원`); a short name that holds or equals its long name, spaces ignored, defines nothing. A reuse comes after the defining sentence (a period after `Ltd.`, `Inc.`, `L.P.`, `Sdn. Bhd.` and like abbreviations, in any letter case, ends none), is not inside a longer word, may drop spaces or add up to three anywhere in the name, and is followed directly by a particle or the copula (with up to two endings; `인` takes none and `임` only a particle, so `사업시행계획인가` is a compound) and then no more Hangul, so a compound (`대출약정금액`), a name alone in a cell, a party list or `예금주: …`, and the letter's own `sender.signatory` are not listed. Callouts (`>`) and house text are read. A long name followed by a space and a conjunction (`가나다물산 주식회사 및 …`) and a name after a short name joined by `와`/`과` (`위탁자와 라마바자산신탁 주식회사(이하 …)`) are known misses, each pinned by a strict `xfail`. Record: `docs/verification-content-checks-20261209.md`.
- The runner's `--previous-docx` and `--locked-text` fill `text_changes` and `locked_text` (hangeul-gosu H6; `content_checks.text_changes`, `content_checks.locked_text`). Both read every part's shown paragraphs (`_shown_parts`: body, notes, headers and footers as the other checks read them, inline code and code panels included, without note marks, pictures and zero-width characters, ends trimmed, empty paragraphs left out, a header or footer paragraph once for the same text). `text_changes` compares paragraph lists part by part: equal starts and ends are set aside, paragraphs that occur once in each list and keep their order are matched (`_anchors`), and each stretch between is read the same way, at most `_MATCH_ROUNDS` times; a stretch with no such paragraph is one entry (`changed`, `added` or `removed`, with `before`, `after`, the last heading and, one paragraph for one, `changed_from`/`changed_to`). Paragraphs rewritten together are never paired by guess, and a moved paragraph is a removal and an addition. Do not use `difflib` there: its matching is quadratic (`tests/test_revision_checks.py` times 300,000 paragraphs). Formatting, pictures, table shape and the table of contents are not compared; spacing inside a paragraph is. `locked_text` takes one paragraph a line as shown (no Markdown), whitespace aside and characters as shown; a paragraph is present when one shown paragraph holds it, never across two; fewer than 8 characters is `too_short` and not checked; a `missing` entry names the nearest paragraph among those that start or end with the same 8 characters, with `locked_part` and `shown_part`: what the two do not share, whitespace aside, by the comparison `text_changes` uses (`_differing_middle`); more than 2,000 lines is an error of the check. Each entry has a `status` (`not_requested`, `compared`/`checked`, `failed`) so that an empty list is not read as a clean comparison; neither changes `ok`, the status or the document, an unreadable file fails only its check (`content_check_errors`), the locked-text and declared-checks files are read in the draft's three encodings (UTF-8 with or without a byte order mark, EUC-KR, CP949: the runner's `_check_file_text` over `md_parser._decode_bytes(detect=False)`, the one decoder) and never by the optional charset-normalizer, which the plugin runtime installs and which reads UTF-16, and a file that holds a NUL byte is refused before decoding (UTF-16 of Latin text has no byte EUC-KR refuses), so a UTF-16 file fails its check in every environment; the earlier DOCX passes `docx-audit`'s XML check before python-docx opens it, and neither file may lie in the new output directory. Record: `docs/verification-revision-checks-20261210.md`.
- The runner's `--document-checks` takes a JSON object whose `term_groups` fill `term_variants` and whose `required` fill `required_items` (hangeul-gosu H12, H13; `content_checks.term_variants`, `content_checks.required_items`). Only what the file declares is read: never infer a group or a required item from the text, and never read a declaration from the document's frontmatter (the checks are the runner's, HD3). Both read `_wording_paragraphs`: every part's shown paragraphs with code panels left out, inline code as object marks and runs of whitespace as one space. A group names expressions that are one thing; it is listed when two or more are shown, each with its count and first place, an expression counted wherever its characters stand (inside a longer word too), the longer read where two of a group start together. A required item is an expression or `{name, any}`; it is present when one shown paragraph holds one of its expressions, whitespace aside, never across two paragraphs. Each entry has a `status` (`not_requested`, `not_declared` when the file lacks its key, `checked`, `failed`); neither changes `ok`, the status or the document; an unreadable file (one in none of the three encodings above), an unknown key or a key written twice fails both entries (`check: document_checks`), a declaration of the wrong shape only its own. Limits (200 groups, 2 to 20 expressions, 60 characters, 500 items) bound the time, which is the number of groups or items times the text. Record: `docs/verification-declared-checks-20261210.md`.
- The runner lists `prose_style` (hangeul-gosu H5; `prose_checks.prose_style`): a closed set of genre-neutral wording points, each a place for an author to judge, never an error; it never changes `ok`, the status or the document. Rules: `double_passive` (a closed list of fifteen stems before 지/진/져/졌/질; `열려`, `닫혀`, `모여`, `바뀌어`, `놓여` were added from grammar, not from counting documents; a plain passive such as `열려 있다` is not listed), `translated_phrase` (`에(게) 있어서`, `을/를 필요로 하…`), `dash` (`—`, `―` between non-digits; not within 24 characters of a paragraph's start unless a sentence ends before it, which is a label's dash), `exclamation` (after a letter, digit or closing bracket; not `!=`), `emoji` (U+1F000 to U+1FAFF only: `△ ✓ ※ ●` are table marks), `contrast_frame` (`단순한/단순히 … 아니라`) and `mixed_endings` (one entry per body table with a column whose cells of ten or more characters, at least three of them, end both as sentences and as nominal phrases; each grid column is judged on its own, so a column of labels that end in `임` or `함` beside a column of sentences is not listed; `columns` names the one-based columns that mix and the counts are of their cells; a cell merged across columns, `w:gridSpan`, belongs to no column and is not counted, and a cell merged down counts once). Owner decision HD5 (2026-12-09): no rule drawn from counting expressions in real documents; do not add gosu's genre rules (`기대된다`, `자리 잡다`), its `천원 → 천 원` rule or a sentence-length rule. Not read: code (`_wording_paragraphs`), quoted text (masked), a paragraph that a line of `--locked-text` or of the house wording holds whole, whitespace aside. The house wording reaches the runner through the DOCX output converter's `house_texts` list (filled like `render_warnings`, from `IBDocumentRenderer.term_sheet_texts`). A new rule needs its case in `tests/test_prose_style.py` and must leave every repository sample unlisted (`test_no_repository_sample_is_listed`). Record: `docs/verification-prose-style-20261210.md`.
- The runner lists `fonts_used` (hangeul-gosu H15; `content_checks.fonts_used`): each font name of every `w:rFonts` in the main document, notes, headers and footers (`runs`) and in the document defaults, the styles in use and the numbering levels (`definitions`), most used first. A style is in use when a paragraph, run or table of those parts names it, when it is a default style, or when such a style is based on or linked to it; do not count every style, since the default template holds about seventy unused ones that all point at the theme font. A theme reference is read as the name the theme part gives and left out when it gives none. It lists what the document names, never what a recipient has, keeps no allow-list, and stays out of `docx-audit`, whose JSON the samples pin. Record: `docs/verification-fonts-used-20261210.md`.
- The runner lists `identifier_shapes` (hangeul-gosu H11; `content_checks.identifier_shapes`). Owner decision HD7 (2026-12-10): resident and foreigner registration numbers only; do not add phone numbers, e-mail addresses, bank accounts or addresses, which stand in letters and term sheets by right. Every part's shown text is read, code included (`_shown_parts`). A number is six digits and seven joined by a hyphen or dash (the full-width hyphen `－` too), a space (a no-break space too) or nothing, not beside another digit or ASCII hyphen, in any script's digits; the first six are a date in the century the seventh digit gives (1, 2, 5, 6: 1900s; 3, 4, 7, 8: 2000s), and the last is the check digit of a resident number (seventh digit 1 to 4) or of a foreigner number (5 to 8, the resident check plus 2). A number that fails that test is not listed, so a made-up or mistyped number is not, unless its date is October 2020 or later, when numbers have no check digit (`check: none`), and it is no valid corporate registration number. A corporate registration number has the same shape (`110111-…` reads as a date) and its own check digit: failing the resident test it is not listed; passing both it is listed with `also_corporate`, never dropped by a label such as `법인등록번호`. The result never repeats a number: `masked`, `context` and `heading` keep the first two digits and the shape, and the runner passes every list that quotes the document (`_QUOTING_LISTS`: markers, notation, short names, totals, prose points, changes, locked wording, term groups, required items) through `content_checks.mask_identifiers` before it writes or returns the result, after every comparison is made (a string is masked by `_listed_masked`, which reads a number through note marks and zero-width characters as the check does); a change's `changed_from`/`changed_to` and a missing locked paragraph's `locked_part`/`shown_part` are worked out again from the masked paragraphs, so a difference inside a number reports no digit. A `context` is cut from the paragraph with its numbers already masked (`_context` cuts `_window` from `_listed_masked`, which keeps every character's place), since the edge of the 30 characters can fall inside a number; header and footer markers are told apart by their contexts as shown. `prose_style` and `term_variants` quote from the text `_wording_paragraphs` gives beside each paragraph (the wording text, character for character, with the digits masked that `identifier_shapes` masks in the paragraph as shown, code included), since a number partly in inline code leaves only a piece in the wording text. A new field that holds a piece of a quoted text is cut from `_listed_masked` text or worked out again in `mask_identifiers`: a piece of a number has no shape to recognise. A new list that quotes the document must be added to `_QUOTING_LISTS`; paths, hashes, diagnostics and render warnings are not masked. It never changes `ok`, the status or the document. Tests never write a number that passes a check: `tests/test_identifier_shapes.py` puts each together at run time, and so must any new test or document. Record: `docs/verification-identifier-shapes-20261210.md`.
- A table column gets room for its widest spaced date (hangeul-gosu H2; owner decision HD1, 2026-12-09: widths only, never a no-break space or any other change to the characters). `TableRenderer._date_widths` measures a date in digits whose numbers are spaced (`2026. 12. 31.`, `2026. 12.`, with a weekday `(월)`; a year is required, and `2026.12.31.` is one word already), in the body size or the bold header size; a period of two joined by a tilde without a space beside it is measured whole, because Word breaks only at the spaces inside its dates. Periods are required first, single dates when the section cannot hold the periods, and nothing when it cannot hold those. A table is laid out again only when a column of the usual estimate is narrower than its date requires (`_too_narrow`), so a table whose dates fit and a table without such dates keep their XML; cells merged across columns require nothing. The term-sheet grid fallback requires the dates together with the header words only when the section holds both. The em widths (`_DATE_DIGIT_EM`, `_DATE_NARROW_EM`, 3% allowance) are no narrower than Malgun Gothic, Batang, Gulim, Calibri, Arial and Times New Roman draw (`tests/test_date_widths.py`, on Windows); do not lower them without that test. Record: `docs/verification-date-widths-20261210.md`.
- The runner lists `table_totals` and `table_totals_checked` (owner decision HD2, 2026-12-09; `document_profiles.table_totals` over `numeric_checks.check_total_rows`). Only rows a spec lists in `total_rows` are compared, never a row found by a label such as `합계`, and they are read from the parsed model's cells as displayed after term substitution (the DOCX does not say which rows were listed; a model built by hand may hold a cell's text in `content` alone). A totals row's range is the body rows after the totals row before it. Rows in `subtotal_rows` are not added unless no other row of the range states an amount in that column. A blank cell, a dash, text without digits and a merged cell state nothing; a scripted amount keeps its tags and is unreadable, as in `schedule`. A footnote mark in a cell is no part of its amount: `_schedule_cell_text`, which both checks read cells through, leaves out runs with a `footnote_id` (`200[^1]` was read as 2001 until 2026-12-10) and tags a `^…^`/`~…~` run that stands beside other text (`400^2^` is unreadable, never 4002); a cell that is one raised run alone reads as before. Columns with the role `text`, `code`, `date`, `percent`, `bps` or `multiple` and cells written as a ratio (`8.3%`, `25bp`) are not added, and a totals cell that is no amount (a label with digits) is skipped. The allowed difference is one display step, the coarsest among the total and the numbers added, for each number added. Kinds: `mismatch`; `unreadable` (a cell with digits that is not one number or not in the unit of the total: that total is not compared); `not_a_sum` (the row states no amount, no row stands in its range, or no row above states an amount in its columns). A totals row that is not the plain sum of its range (costs written as positive numbers, an average without a ratio unit) is listed as a `mismatch`: a known limit, not to be fixed by reading labels. It never changes `ok`, the status, the model's warnings, strict mode or the document; an error is recorded in `content_check_errors` (`check: table_totals`). A listed row the table does not have (a model built by hand) is skipped and moves no range. Record: `docs/verification-table-totals-20261210.md`.
- Preserve blank cells, escapes, codes, dates and numeric presentation. Percent/bps/multiple roles do not rescale numeric values. A financial table without spec roles reads a `date` role from a column whose lowest non-empty header cell, not spread over several columns, is exactly one of `TableRenderer._DATE_HEADER_LABELS`; `_column_roles` is the one place every table path (regular and term-sheet) takes roles from, reads them once per rendered table, and the parsed model keeps `column_types` empty. A date role measures widths on the written text; text and code roles keep the earlier formatted measure (changing it moves sample widths).
- Term values are applied where the parser reads the body (headings, paragraphs, lists, cells, callouts), the title, subtitle and date, and a table's caption, unit, source, as-of date and note; nowhere else, by design (`docs/term-sheet-design-20260929.md` §6.1; widening that is an owner decision). A `{{key}}` of a key the document declares under `terms:` that is shown anywhere else is never printed as written without a word: `TextParser.check_terms` reports `Term reference {{key}} in the <place> is shown as written: term values are not applied there`, strict mode rejects the document and the default mode keeps the output with the diagnostic. It is called beside `TextParser.check_text` in the two places that know what is shown: `IBDocumentRenderer._check_metadata_references` (every frontmatter value a composer shows, read as written, and the term-sheet `prepared_by`, `disclaimer` and confidentiality label; the term-sheet confirmation box where a `confirmation` fence draws it, in `_render_element`) and `ChartRenderer.check_visible_texts` (a drawn chart's title, subtitle (else `y_label`/`unit`), note and source; with charts off the block is a code block and nothing is read, principle V3). The declared keys are those of the model's `metadata.extra["terms"]`, carried by the render's `ReferenceScope.terms`: a model without `terms`, an undeclared key (`{{nope}}`) and the title, subtitle and date, which the parser substitutes, report nothing. A reference is read with the term parser's own pattern (`TERM_REFERENCE_RE`, spaces inside the braces allowed): plain text has no escape, and the term-sheet texts, which are inline Markdown, are read through `tokenize_terms`. It is a document diagnostic: no rejection code, nothing in `content_checks`, and an unused key is still only logged. Not read (known gaps): an image's description, report house wording, a hand-built model's title, subtitle and date. `test_declared_terms_are_reported_exactly_where_they_are_shown_as_written` compares the reports with the output of every profile. Tests: `tests/test_unapplied_terms.py`.
- Strict mode rejects known input loss or rendering failures before saving. Diagnostics do not establish visual or financial correctness.
- Changes to output must have regression tests through actual parsing/rendering and, for layout changes, representative page inspection.
- Frontmatter `version` becomes the custom property `Version`, shown by a `DOCPROPERTY Version` field whose stored result is the version text: after the company in the header (not in office letters) and in the term-sheet footer. Never write the field without the property; Word prints an error for a missing one. `version` keeps the existing metadata display coercion (numbers render as YAML read them).
- `status: draft` adds Word's own VML text watermark (ids `PowerPlusWaterMarkObject…`, which Word's Remove Watermark recognises) to every header part of every section, after all headers exist; Word's gallery alone would mark only one header. `final` or no status adds nothing; any other value is rejected in both modes.
- The renderer writes the document's own core properties: title (not a profile's stand-in title), empty author and comment, and the conversion time. Snapshots already normalise the times. A stand-in title is marked by type (`DefaultTitle`) where profile defaults are made, never recognised by its text; outside the `term-sheet` profile a title over 255 characters is shortened in the core properties only, with a warning, and is not a rejection (a term-sheet title or subtitle over 255 characters is rejected in both modes). An empty `version:` means no version.
- Office letters close before the explicitly named unique H1 in `letter.appendix_heading`; no implicit appendix inference or second assembler. Optional `appendix_label` requires that boundary. Preserve native attachment numbers.
- Office-letter attachments: one is an unnumbered `붙임⇥item.  끝.` line; several are one native list whose first item carries `붙임⇥%1.` through a second list instance on the same abstract definition. `letter.table_end: partial` is the only way to get `이하 빈칸` (first cell of the first blank row after the last written row of the body's final table); never infer it from blank rows. Office-letter numbered lists use `1. 가. 1) 가) (1) (가) ①`; Word has no format for `㉮`, so level eight and deeper is a strict rejection and a 가 stand-in otherwise. Other profiles keep their numbering. Record: `docs/verification-office-letter-20261114.md`.
- Inline HTML breaks must reach Word paragraphs, emphasis, headings, lists and cells without changing code/escaped literals or link URLs.
- Inline `<sup>`/`<sub>`: only a balanced, attribute-free, non-empty, non-nested pair becomes script runs (`TextParser._protect_html_scripts`, inside `_parse_plain_formatting`, after escapes and code are tokens); every other script tag stays text. Emphasis inside the pair is parsed with the existing rules (no new nesting). Tags are matched by name on a stack, and a spaced, attributed or mismatched script tag counts for nesting, so nothing inside it is raised. A pair's runs are `ScriptRun` (a `TextRun` subclass, so documents without pairs keep their model snapshot). An escaped `\<` before a script tag stays text in numbered headings as in ATX headings (`TagMarkedHeading.escaped_tags`, found and restored like `escaped_ats`), and an inserted term value's script tags are escaped (`TextParser.escape_literal`). A script run is never read as a legacy footnote mark (`collect_script_runs` in `ib_render_footnotes.py`, like term runs; only ASCII digits are), and a `schedule` check reads a scripted amount as written with its tags, so it is reported as unreadable and strict mode rejects it. A title or subtitle read from the body (an IB first H1 and its H2, a general profile's first H1) keeps its script runs on the cover, the opening title and the static TOC preview (`metadata.display_runs`, `office_layout.write_script_pieces`); frontmatter values stay plain text. An image whose description is the converter's stand-in `image` (case and spaces ignored) keeps it as alt text but prints no caption unless it is a numbered figure.
- A footnote ID appears in at most one `w:footnoteReference`: Word does not open a document with two (2026-11-14). `FootnoteRenderer._link_repeated_references` runs once after every reference is native (explicit `[^n]` and IB legacy `^n^` alike) and keeps a note's first reference in document order inside a hidden `_Ref_fn_<shown number>` bookmark (IDs from the renderer's allocator); every later reference becomes `NOTEREF _Ref_fn_<n> \f \h`, as Word's own footnote cross-reference writes it, with the shown number cached (Word numbers notes by reference order) and the reference run's formatting on every field run. A note referenced once is untouched. `docx-audit` reports a NOTEREF without its bookmark as an issue and a stale number as a warning (default footnote numbering only). Record: `docs/verification-footnote-rereference-20261114.md`.
- A page-break separator (`## ---`, or `---` with `layout: separator_mode: page-break`) followed by a paragraph leaves no paragraph of its own: `IBDocumentRenderer._move_separator_breaks` gives that paragraph `w:pageBreakBefore` and the separator's bookmark and removes the separator paragraph with an engine spacer (an empty paragraph with no runs) right before it; a paragraph that held only a page break left a blank page when it landed at the foot of a page. A separator followed by a table, another page break, a section break or the end keeps its break; cover, contents, disclaimer and section breaks are not touched. A table of at most `SHORT_TABLE_MAX_ROWS` (7) rows, header rows included, gets keep-with-next on every paragraph of every row but the last (`keep_short_table_together`, every profile), so Word moves it whole; longer tables are unchanged. That is the one place tables get keep-with-next beyond the term-sheet header row; do not raise the threshold or chain the last row without the Word page check, since a table moved whole leaves the foot of the page before it empty (the term-sheet sample's page 3). Figure captions are upright (Hangul has no italic face) and `참고`/`NOTE` callouts have no icon. Record: `docs/verification-pagination-20261210.md`.
- Word's nonprinting pagination squares are not list bullets. Do not globally add or remove keep-lines/keep-next; retain necessary heading controls. Audit warnings and visual-review status are distinct from structural issues.
- Word QA requires a new/empty output directory. Record source/output hashes, actual/expected pages and Word version; `visualReview: pending` is not a visual pass. Inspect every page and record review against the manifest hash.
- Built distributions explicitly include engine code only; never package private reports, QA artifacts or user files. A new engine module must be added to the wheel `only-include` list, the sdist `include` list and ruff's `known-first-party` in `pyproject.toml`.

## Input safety

Document content (body, frontmatter, and the house or theme files it names) is untrusted. Operator CLI/API arguments are trusted.

- Images and logos load only from allowed folders: the source file's folder, plus folders the operator adds with `--asset-root` or `asset_roots`. Text, stream and hand-built-model input has no default folder. Nothing in a document can add a folder.
- Resolve the final location (relative parts, symlinks, junctions) and decide inside/outside **before** checking that the file exists, so the result for an outside path never depends on whether it exists.
- A house logo is restricted when the document names the house file and trusted when the operator does (`--house`, API). Hyperlinks, embedded Base64 images and `data:` URIs are not path-restricted.
- Five limits stop the conversion in both modes and leave no output: input bytes, cells per table, list depth, image bytes, image pixels (`InputLimits`, `--max-*`). Judge size before reading or decoding. Nothing in a document can raise a limit, and there is no unlimited value.
- There are exactly six rejection codes (`asset_outside_root` and five `limit_*`). A coded issue starts with `[code] ` and keeps that prefix inside joined messages. Do not add codes to existing warnings or change their wording.
- Strict rejections raise `StrictValidationError` and limit failures raise `InputLimitError`; both are `ValueError` subclasses and must stay reachable through `__cause__` when wrapped. The renderer's per-element resilience must not turn either into a placeholder.
- A validator that rejects the document's own settings (frontmatter values, table specifications, house or theme content named by the document, terms, checks) runs inside `input_safety.document_validation`, which re-raises the same message as `StrictValidationError`. An error in an operator argument keeps its plain `ValueError`. Do not wrap with a blanket `except Exception`.
- Strings that reach the document from decoded YAML go through `validate_xml_strings`; the Markdown body is checked on the raw text. Strict rendering checks the whole model. Non-strict rendering checks metadata only and keeps per-element resilience for the body; do not widen that check, or documents that convert today get rejected. A `ValueError` that escapes composition is reported as the character rejection only after operator arguments are validated and only when the model really holds such a character; never decide by the error's message.
- Metadata is not type-checked ahead of use: numbers, dates and lists of text render today and must keep rendering. Composers that consume metadata as text run inside `_metadata_text` in `ib_renderer.py`, which reports the `TypeError` or `AttributeError` of a wrong type as a rejection. Wrap a new metadata-consuming composer the same way.
- Load YAML written in or named by a document with `input_safety.load_yaml`, not `yaml.safe_load`: the safe loader raises `AttributeError`, `KeyError` or `IndexError` for some malformed scalars, and it loads alias structures that refer to themselves or expand without bound, which stall whatever walks or prints them. `load_yaml` refuses those (`YAML structure refers to itself`, `YAML aliases expand to too much content`) on the parsed nodes, before construction, because a merge key copies its mapping while values are built; keep the check ahead of `construct_document`, and keep it opening each collection once however often it is aliased. One mapping may hold at most 100 merge keys and at most 100 integer keys of 18 or more characters (merged keys included), and one integer at most 20 colons. Safety hardening of this loader was closed by the owner on 2026-11-13; handle a new finding as its own change, with a reproduction. The allowance must stay out of reach for YAML without aliases; do not replace it with a fixed cap on values.
- The plugin runner and the portable converter stay strict and take no option that adds folders or raises limits. The runner applies the input-size limit before hashing the draft.
- `docx-audit` decides which parts are XML from `[Content_Types].xml` with python-docx's own lookup rules (never from file names), and checks those and every relationship part with the hardened parser before python-docx opens the package.

## Verification gates

- Hand-built XML children go through `ooxml_order.insert_ordered`. The CI job `word-schema` renders every sample and fails on any OOXML-Validator error that `scripts/word_schema_exceptions.json` does not cover; see `scripts/word_schema_validation.md`. The script runs the validator only from an archive whose hash it has just verified. An exception needs a reproduction from a document saved by Word itself, and the reproduction document stays out of the repository.
- `tests/test_sample_snapshots.py` pins the parsed model and every XML part of every sample. A missing snapshot fails. Update only for an intended output change, with `uv run pytest tests/test_sample_snapshots.py --snapshot-update`, and review the diff; a snapshot change in a sample also needs the Word page check below.
- `tests/test_markdown_properties.py` holds four Hypothesis properties (visible text, cell count, literal code and escapes, strict save-or-reject). Do not shrink the generated input or loosen a comparison to pass. Its one strict `xfail` records the intended tree-value emphasis inside code blocks; a new known gap that needs an owner decision is recorded the same way, and fixing one means removing its mark. `tests/test_config_properties.py` applies the save-or-reject property to generated house and theme file content and to YAML aliases, and runs alias cases under a time limit so a conversion that never ends fails instead of hanging the run.

## Converter registry

```python
from converters import get_default_registry

registry = get_default_registry()
model = registry.convert("report.md", profile="business-report")
saved = registry.convert(model, output_format="docx", output_path="out.docx", strict=True)
```

Only `MarkdownInputConverter` and `DocxOutputConverter` are built in.

### Markdown Paragraph Normalization (MD -> Word)

- Soft-wrapped lines inside the same markdown paragraph are merged with spaces.
- Hard breaks are preserved only for explicit markers (`<br>` or trailing `\`).
- Trailing-double-space hard break is **opt-in** only: `MarkdownParser(preserve_trailing_double_space_break=True)`.
- Paragraph text normalization includes:
  - collapse repeated spaces/tabs to a single space
  - trim unnecessary spaces inside parentheses (e.g., `( PFV )` -> `(PFV)`)

Regression coverage is in `tests/test_md_parser.py` (soft wrap merge, hard-break policy, opt-in legacy mode, spacing normalization).

### Markdown reading rules (2026-11)

- Bullet markers are `-`, `*` and `+`. `#` to `######` are headings; levels 5 and 6 are emitted as level 4, the deepest styled level.
- A list marker followed only by whitespace or HTML anchors is text (the marker), like `- ` (`MarkdownParser._list_match`). A table or quote line that matches only without its HTML anchors reads as the line with its leading anchors removed and the rest as written, and continues a table or quote right before it (`_anchor_led_line`). Every pass of `_parse_elements` must consume a line; a branch that takes a line it cannot consume raises instead of looping. Hang regressions and the differential tests run in a child process under a time limit (`tests/test_list_marker_hang.py`); Markdown property conversions run under `_time_limit`.
- In the IB profiles a short numbered line without bold (`1. 개요`; `MarkdownParser._is_numbered_heading`, the legacy rule) is a level-2 heading only when it stands alone. It is a list item, never a heading, when it is indented, when the line right before it was read as a numbered item, or when the line right after it is a numbered item, indented or not (`1. 투자 개요` with `   1. 세부` right below is a list item with its sub-item). `_in_numbered_list` is the one place that decides, and it reads only the lines right beside: a short line set apart by blank lines is a heading whatever came before, because a legacy chapter after a list that ends one below its number (`2. 구조`, a two-item list, blank, `3. 리스크`) cannot be told from a loose list's next item (independent review, 2026-12-20: do not add a rule that reads across blank lines). So the short later items of a loose list are still headings (known limit; removing the legacy rule is owner decision HD29), lone short lines set apart by blank lines (`1. 개요`, blank, `2. 구조`) are still headings, a bold `**1. 개요**` is unchanged, and the general profiles never promote. Do not widen the heading pattern's character class or remove its sentence-ending check: either promotes more lines. Cases: `tests/test_ordinary_markdown.py`.
- A callout is one box until a line that is no quote line. Inside a quote that has started, a bare `>` (nothing but spaces after it) followed by another quote line is a line break in the same callout, one however many bare lines stand together, and a bare `>` at the quote's end is taken with the quote and shows nothing. A quote line that starts a list item (`> - 항목`, `> * 항목`, `> + 항목`, `> 1. 항목`; `_list_match`, as outside a quote) starts on a new line; the marker stays text, and a real list inside a callout is not built. A quote line with its own label (`> [주의] …`, `_QUOTE_LABEL_RE`) right after a bare `>` starts the next callout; without the bare `>` it is text of the same callout, as before. Plain continuation lines still join with a space. The break is the `"\n"` a callout already shows for `<br>`, so the `Blockquote` model keeps its shape. Each line's join is one character and is made in one place (`_join_quote_lines`), which `_extract_blockquote_title`, `_quote_source_body` and `_quote_escaped_ats` all use: join them any other way and the offsets of escaped `@` break. `BLOCKQUOTE_PATTERN` is not widened: a bare `>` outside a quote, `>text` without a space and a paragraph line followed by `>` read as before. Cases: `tests/test_ordinary_markdown.py`.
- A closed code fence is literal, including blank lines and spaces at its end. Do not add spacer text to a blank code line: the paragraph mark sets the line height.
- A backslash escapes any ASCII punctuation character (`TextParser._ESCAPE_RE`). Inside code spans, link destinations and text between dollar signs only the earlier set applies (`_LEGACY_ESCAPE_RE`), so LaTeX commands such as `\%` and `\,` survive in every context. Keep both rules together when adding a path that resolves escapes.
- The table row splitter resolves only an escaped pipe; the cell's inline parse resolves every other escape once.
- Edge cases are pinned in `tests/test_markdown_proposals.py`.

### Table and figure numbers and cross-references (2026-11)

- Only a table whose spec has `id: tbl-…` and a caption, or an image-file line ending in `{#fig-…}` with a description, gets a number. Without an ID the output is unchanged; existing sample snapshots must not change.
- An ID is `tbl-` or `fig-` followed by lowercase letters and digits, words joined by hyphens, at most 35 characters. Underscores are refused because the hidden bookmark is `_Ref_` plus the ID with hyphens turned into underscores.
- A caption is the label run, a `SEQ 표 \* ARABIC` (or `SEQ 그림`) field and `. ` before the title, with the bookmark around label and number. A reference `@tbl-…` / `@fig-…` is `REF _Ref_… \h \* CHARFORMAT`. Word does not recompute fields when it opens or prints a document, so every field carries the correct cached result; keep the format switch, or Word copies the caption's formatting into the body after F9.
- Labels are `표` and `그림` in every profile. No chapter numbers, lists of tables or figures, page references or automatic numbering of tables without an ID (owner decisions, 2026-11-14).
- The new model types are subclasses (`NumberedTable`, `Figure`, `CaptionNumber`, `CrossReference`, `MarkedHeading`, `MarkedBlockquote`) so documents without the feature keep their model snapshot; do not add fields to existing dataclasses for this. Numbers are assigned once per render in `IBDocumentRenderer._caption_numbers` from `numbered_items`, the same list the parser takes its resolvable IDs from (`numbered_targets`); element renderers take the caption prefix from `caption_prefix`.
- One recognizer: `TextParser._reference_candidates` reads the visible text of a run list at once (across emphasis and colour; empty runs add nothing; code, math, images, footnote marks and term values are opaque) for Markdown text (`parse_runs`, `parse_runs_plain`), HTML table cells (`read_references`) and text that cannot hold a field (`check_text`). Do not add a second regular expression or a second scan for references. The grammar: the visible character before `@` is the start of the text, whitespace or an opening bracket or quote; the ID (`[A-Za-z0-9_-]*` after `tbl-`/`fig-`) is read whole, across formatting, then checked; an ID followed by `.` and an ASCII letter or digit is a domain, not a reference; code, math (`$…$`, also where math is not rendered), link destinations, escapes and term values hold none. In a scope, escaped `@`/`$` travel as marks until the scan ends: private-use characters of planes 15 and 16 that the parsed text does not hold (`TextParser.free_marks`), so writing them back changes no input character; outside a scope, or in text without `@`, no mark is used and escapes are resolved as before. Never use a fixed character as a marker: any character can be input. Text that holds every such character is parsed outside the scope with a diagnostic.
- Principle: a document renders exactly as before unless a reference resolves or a caption is numbered. What may resolve comes from the active `ReferenceScope` (`TextParser.reference_scope`): outside a scope nothing is read; the parser parses every document in a scope with no targets, and once more with the IDs of its numbered tables and figures when it has any (no test on the raw Markdown decides whether references are read: emphasis, HTML entities and YAML escapes change what the recognizer sees); the renderer composes in a scope of its numbers. `_read_references` splits a run only around a reference that resolves; every other reference is reported without touching the runs, so nothing is ever joined back. A heading is judged on its source with the `**` markers it is rendered without (`parse_judged_runs`). Text that was unescaped at parse time (callouts, numbered headings) keeps the offsets of its escaped `@` in the `Marked…` subclass (`escaped_ats`, found by `TextParser.escaped_ats`, which unescapes twice with two different characters); it renders from its text as before and is judged on a copy marked with a free character, whose `@` ordinals count escaped ones too. A heading with term values keeps its text with the values as tokens for judging the title it may become.
- A reference that does not resolve (unknown ID, malformed, split by formatting, inside link text, or where no field can go) stays text with a diagnostic and is rejected in strict mode; where it is reported as text, no field is written. Where no field can go: image descriptions (inline images and HTML `data:` images included), footnotes, and frontmatter values. The parser checks descriptions and footnotes as written; for a model built without the parser, the renderer checks every image wherever it stands (`model_images`) and every footnote, with the title, subtitle and date (`_check_unparsed_texts`, `_check_metadata_references`). The title and subtitle are always checked and the date in every profile but `plain`, by the parser before term values are inserted (`MarkdownParser._check_metadata_references`); every other value only where a composer shows it (`IBDocumentRenderer._check_metadata_references`: cover `report_type` (shown in capitals, checked as written), `sector`, `ticker`, `subject_company` or `company`, `analyst`, `recipient`, `analysis_period`, `analysis_basis`; title block `sender.department`, `analyst`, `meeting_time`, `location`, `attendees`, or for a letter `sender.organization`, `recipients`, `cc`; letter closing `attachments`, `sender.signatory` or `sender.organization`, `document_no`, `sender.department`, `sender.contact`, `letter.appendix_label`; header `sender.organization` or `company`, and `version` except in a letter; disclaimer page `company`; term sheet `version`, `prepared_by`, `disclaimer`, confidentiality label). Values are read as shown: plain text, except term-sheet texts (inline Markdown); term-sheet metadata is rendered outside any reference scope. Keep that list in step with the composers; `test_metadata_references_are_reported_exactly_where_they_are_shown` compares it with the output of every profile. The same list decides where a declared term reference is reported (`TextParser.check_terms`, under Profiles and configuration).
- Table spec `id` errors in shape, repetition or a missing caption reject the document in both modes, like other table spec errors. An `id` on a table with no columns, which is not drawn, is a diagnostic: strict mode rejects it, the default mode gives the table no number and references to it have no target.
- Fifth check: no reference stays text without a word. An `@tbl-…`/`@fig-…` written right after a character that is neither a boundary nor part of an address (`@tbl-a,@tbl-b`, `@tbl-a~@tbl-b`, `참조:@tbl-a`, `다음@tbl-a`) is still no reference and its runs are never touched, but when its ID is one of the scope's targets the recognizer returns it as `attached` and `_read_references` reports it (strict mode rejects); an ID that names nothing, an address (`user@tbl-x`) and a doubled `@@` stay silent. The report is made for Markdown text only: a frontmatter value shown as plain text shows its backslashes and backticks, so `check_text(markdown=False)` passes no targets. The prefix is matched in any letter case so that `@Tbl-a` is reported by the ID check; `TextParser.escape_literal` (`_REFERENCE_AT_RE`) ignores case to match, so an inserted term value is still never a reference. Chart and diagram fences are code blocks: their text is never read. A chart's own title, subtitle (else `y_label`/`unit`), note and source are checked as plain text in both styles, once, before the style is chosen (`ChartRenderer.check_visible_texts`): a reference there is reported, never a field; the classic picture and XML do not change. A declared term reference there is reported in the same place (`TextParser.check_terms`).
- Principle P6 (fourth check): a reference that resolves changes nothing but its own text. Compared with the same document without the ID, text, number formatting, colour, bold, alignment and column kinds outside the reference are the same; only measured column widths may differ. A `CrossReference` records whether the runs beside it were cut from its run (`joined_before`, `joined_after`); `reference_groups` gives the runs as written, and every decision made from a run's text (table number formatting) is made on them. The static TOC preview keeps the heading text as written and replaces only resolved references (`reference_preview_text`). `test_a_reference_in_a_cell_changes_nothing_else_in_the_table` and `test_random_text_renders_alike_with_and_without_its_target` compare both renders.
- IB metadata read from the body (`_infer_metadata_from_elements`) is filled inside the parser's reference scope, by `parse_markdown_file` only (the text parser keeps the stand-in title; E8 pins both). The inferred title is judged on its source; a value read from a leading label paragraph is an `InferredText` carrying the references that resolved there, which the renderer reports where the value is shown instead of reading its text again.
- Only drawn captions are numbered: `table_is_drawn` decides for the numbering and the table renderer alike. After composition, `_check_caption_order` compares the caption numbers actually written with the numbers worked out and reports a difference. A `{#…}` after an image that is not a numbered figure line is reported at render time (`figure_id_problem`), wherever the image stands.
- `docx-audit` reports a REF/PAGEREF field without its bookmark as an issue and a stale cached reference or caption number as a warning. It reads quoted bookmark names and nested fields, judges numbering order only for `SEQ` sequences with no switch or `\* ARABIC` alone, and checks the main body only (not headers, footers or footnotes).
- Tests: `tests/test_captions_crossrefs.py`; sample `samples/qa/captions.md`.

### Charts (E10, 2026-11)

- Owner decisions 2026-11-14: the IB/consulting style is the default for every chart (`chart_style: standard`); `chart_style: classic` draws a `bar`, `line` or `waterfall` that uses only the pre-E10 keys exactly as before, and every other chart in the standard style. Do not change `render_chart_png` or the classic path: the `classic-charts` corpus snapshots and the figure-element snapshot in `tests/test_chart_ib_style.py` pin them.
- The picture holds only the plot. Title and subtitle (else `y_label`/`unit`) are Word paragraphs above it, note and source below, with keep-with-next on those paragraphs only. Texts are written as given and are plain text, not Markdown; the engine adds only the profile's `CHART_NOTE_LABEL`, `CHART_SOURCE_LABEL` and default `CHART_TOTAL_LABEL`. A reference in them is reported, never a field.
- Numbers the engine works out: the waterfall total and, only with `totals: true`, stack totals; each is the exact sum of the written decimals (`exact_sum`), rounded once. Never rescale values. Rounding (owner decision 2026-11-14): a standard chart writes every number in the picture, value-axis ticks included, through `_Drawer.fmt` / `round_half_up_text`: the float's shortest decimal text (`written_decimal`), a 5 away from zero as a spreadsheet rounds, the decimal places of `format_value`, and no parentheses for a negative amount that rounds to zero. The classic style keeps `chart_renderer.format_value` (ties to even on the binary float); do not change that function or route the standard style back through it. Numbers are floats: one with more than 17 significant digits is written as the nearest float's shortest decimal.
- One accent (the theme's `NAVY`) and greys chosen by grayscale distance (`ChartTones`): 2 tones at least 60, 3 at least 50, 4 at least 40, waterfall balances 45 from the accent (0–255 luma). The Hypothesis test checks any accent colour; if a change misses a gap, fix the choice rule, never the threshold. More than four compared series is a rendering warning, not a rejection; `stacked_bar` takes at most four.
- Chart numbers (last E10 commit): `id: fig-…` in a valid chart spec makes a `NumberedChart`, numbered as a figure (`SEQ 그림`, shared count with images) before its title in the title paragraph; it needs a title. `numbered_items(elements, charts_drawn)` is still the one list: parser and renderer pass the same `charts` setting (principle V3 below), so a chart that is not drawn gets no number and is no reference target. A chart with an ID is always drawn in the standard style. The ID's shape is judged there, so a bad ID leaves the chart drawn without a number.
- The final rule for values (N-final; third and fourth independent reviews and self-reviews, 2026-11-14 and 2026-11-15; it replaces principles N, N2, N3): every number a chart type writes is drawn only where it is (a) whole inside the picture, (b) clear of every other text, (c) clear of every mark it is not written in: other bars and segments, every `axes.lines` line with its width and every point marker (its own series' included), reference lines, the zero line and visible spines, waterfall connectors (`_Drawer.marks`; grid lines and the range overlap tint are not marks); only rule `inside` lies on its own bar, (d) on its own mark (`_Spot.rule`: `inside` its bar, `end` within `MAX_GAP` = 16 pt over or under its bar or point, `side` level with its row within 16 pt) with its own mark the nearest to the text's centre, bars and plotted points together: no other mark of the same kind nearer than its own by more than `NEAREST_MARGIN` = 3 pt, and its own nearer by at least that margin than every mark on the text's own centre line, which only distance tells apart: every mark of the other kind (a point of any series for a bar's value, a bar for a point's value) and, for a point's value, every other series' point of the same category. Whose a mark is, is read from the record of what was drawn (a bar in `_Label.owners`, a point's series line and category index in `_Label.point` and `_Drawer.points`, a stack in `_Drawer.stack_of`), never from where it lies (fifth review, 2026-11-15): another series' point of the same category is a rival also on the value's own spot, and in (f) only the two pieces of the value's own series' line that meet at its own point, and its own marker, are not counted; another series' line counts also when it leaves from the same spot. One exception, `_Drawer.twins`: two series' points of one category within 0.5 px that are written with the same text share the number; it is written once and the value not written is not listed as missing (`_Drawer.shared`); with different texts the value is left out and named. Do not tell a mark's owner by nearness again, in the engine or in `tests/test_chart_final_rule.py`, which finds a series' line by the values it plots. Exception to (d), approved in the fourth review (D3): in `hbar` and `range` a value runs sideways from its bar's end, where a longer bar of the next row is always nearer, so rule `side` is judged by the text's centre lying within its own row's height and 16 pt beside the bar, never by the nearest bar; do not add the distance test there. (e) `beside` for a stacked segment: inside the category's column, above the baseline, the text's centre within its own segment's height, not level with another value beside the same bar, and not as high as a whole other segment of that bar (1 px or more, wholly within the text's height). (f) A value written outside its mark (`end`, `side`, `beside`) has nothing in the band between the text and its own mark (`_Drawer._band_is_clear`: the rectangle joining the two, as wide or as high as the text, from 1 px off the mark): no other bar or segment, no line's centre, no point marker, no reference line; the two pieces of a point's own line that meet at the point are not in it. Line-end names and reference texts (`free`) follow (a) to (c), and a line-end name is nearest to its own line's end (no other end nearer to its centre's height by more than the margin); when one is left out, a second warning names the line or reference line drawn without a name. A line-end name is broken at 40 % of the picture width (`end_text`). A value with no such place is left out and named in one warning per chart (`... value(s) not written in the picture for lack of room: category, series: value; ...`). `_Drawer.settle` places, then `_Drawer.verify` measures the drawn figure again and removes a value that fails. Never a rejection; do not add candidate places or leader lines to keep a value: narrow the rule or leave the value out. Value and bar artists carry a `gid` (`value\tcategory\tseries\tnumber`, `bar\tcategory\tseries`). `settle` and `verify` share one rule list (`fits`), so they cannot catch what the list lacks: `tests/test_chart_final_rule.py` is the independent measure (values and marks drawn separately and compared on pixels, distances to every bar and point, expected numbers worked out with `Decimal`, the reviews' documents and a fixed-seed sample); a new rule or chart type needs its case there. Do not make that test call the engine's check or formatter, and do not loosen it, `tests/test_chart_placement.py` or `tests/test_chart_value_labels.py` to pass. The standard layout is `_Drawer.fit_inside` (no `tight_layout`, whose Python warning reached the CLI); texts go through `plain` so a `$` never starts mathematical notation; values beyond `SAFE_MAGNITUDE` are drawn at a power-of-two scale (`_safe_scale`) and written at their own; a line chart's value axis keeps a tick only when its text, read as a decimal, is the shortest decimal of the float the tick is drawn at, and no other kept tick has the same text (`keep_true_ticks`; compared as `Decimal`, never within a tolerance; a tick is moved to that float only by the locator's arithmetic noise, at most four units in the last place of the axis's largest number and a billionth of the axis; fewer than two kept ticks means no axis numbers). A stacked segment of 0 writes no value. Long legend and category names are broken (`fit_text`); a fixed text that still leaves the picture or overlaps is a warning.
- Chart warnings are made by `_Drawer.note`, which logs once (`logger.warning`) and appends to the renderer's warnings, the same way as the alt-text warning; nothing else prints them (`tests/test_chart_delivery.py` checks the CLI, the registry sink and the agent runner).
- A standard chart picture is at most the section's body height less `ChartRenderer.CHART_TEXT_ROOM` (1.1 in), narrowed in proportion (`ChartRenderer.fitted_width`); the 0.5 in minimum never exceeds the body height itself. The 1.1 in is a fixed allowance, not measured from the texts (known limit). Classic pictures are untouched.
- Principle V3 (third independent review, 2026-11-14; it replaces V2's added reason): with charts off (frontmatter, CLI or API override) a chart block is a code block in every respect: XML, diagnostics and warnings are those of the document before chart IDs existed, whatever the block and the body's references hold. Reference targets hold only charts that are drawn (`numbered_targets(elements, charts_drawn)`). The parser does not know the renderer's setting, so when a chart ID would be a target it reads the document both ways. It returns one model, read for its own setting, with one record on the model object alone (`fold_chart_reading`; the plain attribute `_chart_setting`, not a dataclass field, so model snapshots are unchanged): the parser's setting, the model read for the other setting and a copy of the model as parsed. The contract (fifth review, 2026-11-15; it replaces the fourth review's exchange of single parts between the readings, which is not to be brought back): G1, the record is on the model alone; elements and metadata carry nothing, two readings that are equal leave no record, `copy.deepcopy` and pickle keep it, and `dataclasses.replace` makes a model without it (approved limit: such a model is drawn as given, like one built by hand; to draw with another setting, give the parser that setting). G2, a render with the parser's setting, or of a model without a record, draws the model it is given. G3, a render with the other setting of a model equal in value to its copy as parsed (dataclass `==`, diagnostics included; identity is not looked at) draws the other reading, whole (`chart_setting_reading`; on a copy, the caller's model is untouched). G4, a render with the other setting of a changed model draws the model it is given and adds one diagnostic for the document (`The document was changed after it was parsed with charts off; …`), whatever was changed; strict rejects; the parser's diagnostics are left alone. A model that holds a NaN can compare unequal to its own copy (always after pickling) and takes G4. The renderer logs the diagnostics only the drawn reading has. `tests/test_chart_setting_model.py` pins G1 to G4, the fifth review's reproductions and what a model without a record gives under the other setting. With charts off the output is V3's in every case the record covers. A caller that overrides the chart setting passes the same setting to the parser, as with the profile (`MarkdownParser(charts=...)`, `parse_markdown_file(charts=...)`; CLI and registry do). Never filter diagnostics instead: the runs would stay split. A chart that is on but not drawn for a spec error keeps the existing rule (strict rejects, default keeps the code panel). `tests/test_chart_off_code_block.py`.
- Principle V: any YAML value in any chart key validates or raises `ChartSpecError`, nothing else; with charts off every chart block becomes a code panel (`tests/test_chart_spec_properties.py`). Check a value's type before using it in a set or dict lookup.
- A key on a type it does not apply to is a chart specification error. Spec errors keep the existing rule: strict rejects, non-strict keeps the code panel with a diagnostic. No new rejection codes.
- A chart picture always has a description (its title, else `Chart N`), in both styles and with a number, so it never adds an alt-text warning, in the renderer or in `docx-audit`; chart renderers call `ImageRenderer._apply_alt_text` only, never `warn_missing_description`. A footnote mark (`[^1]`) in a chart's title, subtitle, note or source is plain text: it adds no footnote reference, so a footnote also referenced in the body keeps one native reference (`tests/test_chart_alt_text_and_footnotes.py`).

## Dependencies

- **pyyaml** - YAML frontmatter parsing
- **python-docx** - Word document generation
- **matplotlib** - Existing math and diagram rendering
- **charset-normalizer** (optional) - Better encoding detection for Korean text

---

## Code Style Guidelines

### Python Version
- **Python 3.12+**
- Python floor raised to 3.12 by owner decision D1 on 2026-09-29

### Type Hints
Use built-in generics and `X | None`; import abstract types from `collections.abc`. `ruff check` enforces this (pyupgrade rules).
```python
from collections.abc import Mapping

def parse(lines: list[str]) -> tuple[DocumentMetadata, list[str]]:
    ...

def find(options: Mapping[str, str], key: str) -> str | None:
    ...

def render(self, model: DocumentModel) -> Document:
    ...
```

### Docstrings
Use Google-style docstrings with Args/Returns sections:
```python
def parse_cell(text: str, is_header: bool) -> TableCell:
    """
    Parse a single table cell.

    Args:
        text: Raw cell content from markdown
        is_header: Whether this cell is in the header row

    Returns:
        TableCell with content, runs, and detected properties
    """
```

### Data Models
Use `@dataclass` with type hints. Use `frozen=True` for immutable config:
```python
@dataclass(frozen=True)
class IBStyle:
    """IB Bank styling constants"""
    NAVY: RGBColor = RGBColor(0, 51, 102)
    BODY_FONT: str = "Calibri"

@dataclass
class TableCell:
    """A cell in a table"""
    content: str
    runs: list[TextRun] = field(default_factory=list)
    is_numeric: bool = False
```

### Enums
Use `Enum` with `auto()` for type-safe element classification:
```python
class ElementType(Enum):
    HEADING_1 = auto()
    HEADING_2 = auto()
    PARAGRAPH = auto()
    TABLE = auto()
    LATEX_BLOCK = auto()
```

### Regex Patterns
Compile patterns as class attributes for performance:
```python
class TextParser:
    # Compiled regex - class-level cache
    _BOLD_SPLIT_RE = re.compile(r'(\*\*.*?\*\*)')
    _ESCAPE_RE = re.compile(r'\\([~.*"\'()\[\]{}|_-])')

    @classmethod
    def parse_runs(cls, text: str) -> list[TextRun]:
        parts = cls._BOLD_SPLIT_RE.split(text)
        ...
```

### Class Organization
- Use `@staticmethod` for utility methods without self dependency
- Use `@classmethod` for factory methods or methods using class-level data
- Group related functionality into focused classes (single responsibility)

### Section Comments
Use Unicode box-drawing for major sections:
```python
# ═══════════════════════════════════════════════════════════════════════════════
# SECTION NAME
# ═══════════════════════════════════════════════════════════════════════════════
```

### Changelog in Docstrings
Document version changes in module docstrings:
```python
"""
MD Parser Module for IB Style Word Report Converter

Changelog (v3):
    - NEW: LaTeX block equation parsing ($$ ... $$)
    - ENHANCED: Encoding detection with charset_normalizer fallback
    - FIXED: heading level mapping (## -> level=2)
"""
```

---

## Error Handling

### Element-Level Resilience
Non-strict rendering continues with diagnostics if an element fails. Strict rendering must reject the output before saving. The reference is the element loop in `IBDocumentRenderer` (`ib_renderer.py`):
```python
for idx, element in enumerate(model.elements):
    try:
        self._render_element(element)
    except InputLimitError:
        raise  # a limit is never turned into a placeholder
    except Exception as exc:
        message = f"Element {idx} ({element.element_type.name}): {exc}"
        self.errors.append(message)  # strict mode rejects the document on these
        logger.warning("%s", message)
        # Insert visible error marker in document
        p = self.doc.add_paragraph(style=STYLE.STYLE_IB_BODY)
        FontStyler.apply_run_style(
            p.add_run(f"[Render Error: {element.element_type.name}]"),
            italic=True,
            color=STYLE.RED,
        )
```

### File I/O with Encoding Fallback
Handle Korean text encoding gracefully:
```python
def _read_with_encoding(file_path: Path) -> str:
    encodings = ["utf-8", "utf-8-sig", "euc-kr", "cp949"]
    for enc in encodings:
        try:
            return file_path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    raise UnicodeDecodeError(...)
```

### Safe Save with Lock Handling
```python
from md_to_word import safe_save

# Atomic save; when the file is open in Word it saves beside it under a
# timestamped name and returns that path.
saved_path = safe_save(doc, output_path)
```

---

## Naming Conventions

| Category       | Convention          | Example                        |
|----------------|---------------------|--------------------------------|
| Classes        | PascalCase          | `TableParser`, `IBDocumentRenderer` |
| Functions      | snake_case          | `parse_markdown_file`, `render_runs` |
| Constants      | UPPER_SNAKE_CASE    | `PARENT_DIR`, `OUTPUT_SUFFIX`  |
| Private        | Leading underscore  | `_BOLD_SPLIT_RE`, `_parse_cell` |
| Type aliases   | PascalCase          | `ElementContent`               |

---

## Import Order

```python
# 1. Standard library
import re
import sys
import time
import logging
from pathlib import Path
from collections.abc import Mapping
from dataclasses import dataclass, field
from enum import Enum, auto

# 2. Third-party
import yaml
from docx import Document
from docx.shared import Inches, Pt, RGBColor

# 3. Local modules
from md_parser import DocumentModel, parse_markdown_file
from ib_renderer import IBDocumentRenderer
```

---

## Logging

Use the `logging` module, not print statements:
```python
logger = logging.getLogger(__name__)

logger.info("Parsing: %s", self.md_file_path.name)
logger.warning("Table row %d has %d columns (expected %d)", i, len(cells), col_count)
logger.debug("Encoding detected: %s", result.encoding)
```

Custom formatter for CLI output:
```python
class LogFormatter(logging.Formatter):
    PREFIXES = {
        logging.INFO: "[INFO]",
        logging.WARNING: "[WARNING]",
        logging.ERROR: "[ERROR]",
    }
```

---

## Adding New Element Types

1. Add to `ElementType` enum in `document_model.py`
2. Create dataclass for the element data
3. Add parsing logic in `MarkdownParser._parse_elements()` (`md_parser.py`); a block scanner goes in `md_parse_blocks.py`
4. Add rendering logic in the matching `ib_render_*.py` file (create Renderer class; block elements go in `ib_render_blocks.py`) and re-export it from `ib_renderer.py` as `Name as Name`
5. Register in `IBDocumentRenderer._render_element()` (`ib_renderer.py`)

---

## Korean Text Handling

- Font slots (2026-12-20): every font slot (`ascii`, `hAnsi`, `eastAsia`, `cs`) of every run and paragraph mark resolves to a font the render's style names, never through a theme attribute. The template's theme gave Cambria and, for Hangul, a face Word picks by `w:themeFontLang` (`ja-JP`, not to be changed).
  - The document defaults name `STYLE.BODY_FONT` for `ascii`, `hAnsi` and `cs` and `STYLE.KOREAN_FONT` for `eastAsia` in every profile (`FontStyler.name_default_fonts`, called by `DocumentStyler.create_styles`). A run or style that names some slots takes the rest from there, so a new run needs no font to stay off the theme.
  - The East Asian slot is always one of the style's Korean fonts: `KOREAN_FONT`, or `COVER_FONT` and `TOC_FONT` where the cover and the contents set their font in every slot (`FontStyler.apply_run_style(korean_font=...)`, the `toc` styles). `apply_run_style(font_name=...)` names a Latin font and never writes it into the East Asian slot: Arial and Calibri have no Hangul, so Word substituted a font of its own (Batang on a Mac). Write the slot through `FontStyler.set_east_asian_font`, never with a Latin name.
  - `set_east_asian_font` removes the theme attributes of a template style it touches (`w:cstheme` too).
  - The contents and footnote styles are Word's built-in ones, not custom: `toc 1` to `toc 4` (IDs `TOC1` to `TOC4`), `footnote text` (`FootnoteText`: `SMALL_SIZE`, single spacing, no space after) and `footnote reference` (`FootnoteReference`: raised). Word writes an updated contents entry and a note in the style of that name; a custom style named `TOC 1` is never used, and the entries came out in the document defaults. Look them up as `doc.styles["toc 1"]`. The static contents preview keeps its direct formatting.
  - `tests/test_font_slots.py` resolves every run and paragraph mark of every corpus document by itself (run, character style, paragraph style, table style, defaults) and must not call the engine's font code.
  - Known limits, measured in Word for Mac 16.114. When Word updates the contents it writes each entry's paragraph mark with the theme's minor font by itself, so an exported PDF still embeds Cambria for one blank glyph per entry; the entry's text is in the `toc` style. Only the theme's own minor font would change that, which is a separate owner decision. An empty spacer paragraph (after a table) takes its line height from the defaults' font, so it is taller than under the theme's Cambria: about 0.6 pt with Calibri, 7 to 9 pt with Malgun Gothic.

- Korean sentence endings for boundary detection:
```python
SENTENCE_END_RE = re.compile(
    r"(다|요|음|함|임|됨|것|수|점|니다|입니다|습니다)\."
    r"(?=[가-힣A-Z\[])"
)
```

---

## Common Pitfalls

1. **Empty catch blocks** - Always log or handle errors explicitly
2. **Regex without compile** - Compile patterns as class attributes
3. **Missing type hints** - All public functions should have type hints
4. **Print vs logging** - Use logging module for all output
5. **`zip()` without `strict=`** - Pass `strict=True` only where the surrounding code guarantees equal lengths; otherwise write `strict=False` explicitly
6. **Unformatted code** - Run `uv run ruff format .`; CI rejects unformatted files

---

## Configuration

The project uses `uv` for package management with `pyproject.toml`.

```bash
# Install dependencies
uv sync

# Install with optional features (better encoding)
uv sync --extra full

# Install dev dependencies
uv sync --extra dev
```

Claude settings are in `.claude/settings.local.json` for allowed permissions.

---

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
