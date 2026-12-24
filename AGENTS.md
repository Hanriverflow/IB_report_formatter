# AGENTS.md - IB Report Formatter

> Markdown → Word engine for IB reports and Korean business documents.

This file holds what every task needs. The detailed rules are in `docs/agents/`. They are binding, not background: before you change a file named in the map below, read the guide beside it.

## Which work is this?

- **Write or revise a document from source material:** follow `.agents/skills/ib-document/SKILL.md` (`$ib-document`) in this source project, or `skills/setup/SKILL.md` and `skills/ib-document/SKILL.md` in an installed Claude Code/Codex plugin. Read the skill by path if automatic discovery is unavailable. Change the two `ib-document` skill files together.
- **Change the engine:** the rest of this file. The host supplies the LLM and orchestration; this repository remains the deterministic MD→DOCX tool.

## Boundaries

- Word→MD development is deliberately retired by the project owner. Do not restore the inverse CLI/parser/renderer/OMML converter or roundtrip audit as a roadmap item. Use external projects for reverse conversion. Historical source: `d819bbb` / `codex/archive-word-to-md-d819bbb`.
- Keep real deal documents and real institution house files outside the repository; samples and tests use fictional names and freshly written boilerplate only. Keep real source and output files outside it too.
- Never send files, and never send the result JSON.
- Never change source facts or remove checks merely to obtain a passing render.
- Candidate work and owner decisions listed in a plan are not active requirements until the owner approves them. A decision the guides record as the owner's (D…, HD…, or dated) is changed only by the owner. Plans, records and what is still open: `docs/agents/history.md`.
- Do not loosen a test, a threshold or generated input to pass.
- Do not delete unrelated/unreadable legacy temp directories in the repository.

## Commands

```sh
uv sync --extra dev
uv run ruff check .
uv run ruff format --check .
uv run mypy .
uv run pytest tests/
uv build
uv run md-to-word input.md output.docx --strict
uv run md-to-word input.md output.docx --profile plain
uv run md-to-word samples/profiles/office-letter.md letter.docx --strict
uv run md-to-word --list-profiles
uv run md-to-word samples/profiles --batch
uv run docx-audit letter.docx
uv run md_formatter.py input.md output.md
uv run md-format converted.md term-sheet.md --converted-term-sheet
```

Existing `md_to_word.py` and `ib-report` remain entry points. On Windows, use a fresh absolute pytest basetemp under the actual OS temp directory. Check Word pages with `scripts/word_visual_qa.ps1` on Windows and `scripts/word_visual_qa_mac.py` on a Mac.

## Map: what to read before a change

`Markdown → MarkdownParser → DocumentModel → IBDocumentRenderer → DOCX`

A change that touches a topic in another row needs that guide too.

| Files | Guide in `docs/agents/` |
|---|---|
| `md_parser.py`, `md_parse_text.py`, `md_parse_frontmatter.py`, `md_parse_tables.py`, `md_parse_html_tables.py`, `md_parse_blocks.py`; input cleanup: `md_formatter.py`, `deep_md_cleaner.py`, `converted_md_cleaner.py` | `markdown-reading.md` |
| `document_model.py`, `term_variables.py`; captions, `@tbl-`/`@fig-` references and `{{key}}` terms anywhere | `references-and-terms.md` |
| `document_profiles.py`, `ib_render_tables.py`, `numeric_checks.py`; totals, table roles and widths | `tables.md` |
| `chart_renderer.py`, `chart_render_standard.py`, `diagram_renderer.py` | `charts.md` |
| `ib_render_media.py`, `ib_render_fonts.py`, `render_styles.py`; alt text, photo location, font slots | `images-and-fonts.md` |
| `ib_renderer.py`, `ib_render_text.py`, `ib_render_blocks.py`, `ib_render_document_style.py`, `ib_render_footnotes.py`, `office_layout.py`, `term_sheet.py`; letters, properties, footnotes, page breaks | `letters-and-layout.md` |
| `content_checks.py`, `prose_checks.py`, `scripts/agent_render.py` | `runner-checks.md`; for `office_notation` and `abbreviation_reuse`, `office-notation.md` |
| `input_safety.py`, `docx_audit.py`; paths, limits, rejections, YAML | `input-safety.md` |
| `ooxml_order.py`, snapshots, property tests, Word schema and page checks | `verification.md` |
| `delivery_review.py`, `review_screen.py`, `report_notices.py`, `report_layout.py`, `report_pair.py`, `reviewed_copy.py`; `data_spec.py`, `data_units.py`, `data_excel.py`, `data_metrics.py`, `data_evidence.py`, `data_draft.py`; `revision_inputs.py`, `revision_sources.py`, `revision_scope.py`, `revision_tables.py`, `revision_charts.py`, `revision_pages.py`, `revision_history.py`, `revision_review.py`; both skills | `workflows.md` |
| `md_to_word.py`, `converters.py`, `cli_utils.py`, `stream_utils.py`; a new element type, module or feature | `architecture.md` (every module's responsibility) |

## Rules for every engine change

- Seven profiles: `ib-report` (legacy default), `ib-memo`, `plain`, `office-letter`, `business-report`, `meeting-minutes`, `term-sheet`. The four general ones must not infer IB financial table semantics or promote short numbered text to headings.
- Explicit CLI/API options override YAML, then profile defaults. Pass profile to the parser as well as renderer when overriding.
- Use one renderer per concurrent job. CLI/API/registry must share `IBDocumentRenderer.render`; do not reintroduce a second document assembler.
- Keep styles immutable and scoped. Do not replace a process-global style instance, capture theme-dependent values in default arguments, or cache styles across requests.
- Import from `md_parser` and `ib_renderer`; the `md_parse_*.py` and `ib_render_*.py` files are internal.
- Never guess what the author did not declare: a sensitivity table's base case, totals rows (never from text such as `합계`), currencies, term groups, required items, an appendix or `이하 빈칸`.
- Preserve blank cells, escapes, codes, dates and numeric presentation.
- Document content (body, frontmatter, and the house or theme files it names) is untrusted: nothing in it can add an asset folder or raise a limit, and its YAML loads only through `input_safety.load_yaml`. Operator CLI/API arguments are trusted.
- Strict mode rejects known input loss or rendering failures before saving. A limit or strict rejection never becomes a placeholder. There are exactly six rejection codes; do not add codes to existing warnings.
- Content checks go in the runner's result only and never change `ok`, the status or the document. A new list that quotes the document must be added to `_QUOTING_LISTS`, so that registration numbers stay masked. No test or document writes a registration number that passes a check.
- Hand-built XML children go through `ooxml_order.insert_ordered`.
- Changes to output must have regression tests through actual parsing/rendering and, for layout changes, representative page inspection. Update snapshots only for an intended output change, and review the diff.
- Diagnostics do not establish visual or financial correctness. `delivery_readiness` is never an approval, and `visualReview: pending` is not a visual pass.
- Built distributions explicitly include engine code only; never package private reports, QA artifacts or user files. A new engine module must be added to the wheel `only-include` list, the sdist `include` list and ruff's `known-first-party` in `pyproject.toml`, to the map above (`tests/test_module_layout.py` checks it) and to `docs/agents/architecture.md`.

## Code style

- Python 3.12+ (owner decision D1, 2026-09-29). `uv run ruff format .` before you finish; CI rejects unformatted files.
- All public functions have type hints and Google-style docstrings. Use `@dataclass(frozen=True)` for immutable config. Document version changes in module docstrings.
- Compile regex patterns as class attributes. Use the logging module for all output, not print. Always log or handle errors explicitly.
- Pass `strict=True` to `zip()` only where the surrounding code guarantees equal lengths; otherwise write `strict=False` explicitly.
- Examples, naming, error handling and saving: `docs/agents/code-style.md`.

## Keeping this file short

A detailed rule goes in its guide and a finished piece of work in `docs/agents/history.md`; only a rule that every task needs goes here. Keep this file under 200 lines and well under 32 KiB, Codex's default limit for project instructions.
