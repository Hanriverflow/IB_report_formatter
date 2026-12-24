# Workflows around the engine

Read before you change the authoring skills, the runner's delivery result, data memos, revision review or the reviewed copy. Shared rules are in `AGENTS.md`.

## Document-authoring skills

For requests to **write or revise a document from source material**, the source-project workflow uses `.agents/skills/ib-document/SKILL.md` (`$ib-document`). Installed Claude Code/Codex plugin work instead uses `skills/setup/SKILL.md` and `skills/ib-document/SKILL.md`, calling `scripts/plugin_runtime.py` to keep dependencies and outputs outside the plugin; see `docs/plugin-guide.md`. Both workflows remain supported. The host supplies the LLM and orchestration; this repository remains the deterministic MD→DOCX tool. Read the applicable skill by path if automatic discovery is unavailable. This routing does not apply to ordinary engine development.

The source-project workflow records source facts and unresolved conditions, drafts profile-aware Markdown/YAML, runs `scripts/agent_render.py` in strict mode, and reviews diagnostics with at most two repair revisions. Keep real source/house/output files outside the repository. Never change source facts or remove checks merely to obtain a passing render. Source review, structural audit and actual visual review are separate statuses. Both skill files open with the same "Choose the procedure" table (author from source, convert only, revise part of a draft, check only, each with what not to do), the order of precedence, "Revise part of a draft" (the runner's `--previous-docx` and `--locked-text`), "Declared checks" (`--document-checks`) and a four-list "Handoff note"; `tests/test_skill_procedures.py` keeps the two files alike and every option, result entry and warning they name real, so change both files together. Beginner instructions: `docs/codex-start.html`.

## Pre-delivery safeguards (R1–R7)

The totals tolerance rule of R1–R7 is in `tables.md`.

Untagged copies must store neither `ibrep.term.*` nor `ibrep.checks`; keep pre-save checks. `delivery_readiness` is separate from `ok` and never an approval. Do not put excerpts in the summary or send the result JSON. `report_notices.py` applies only to IB reports/memos; `delivery_review.py` shares checks with the portable converter.

## Data-backed memos (R8–R14)

Data-backed IB memos R8–R14: [usage](../data-report.md), [verification](../verification-data-20261219.md). `scripts/data_report.py` and plugin `data-report` prepare ordinary Markdown before calling the existing strict runner. No workbook path in the brief or Markdown, no spreadsheet execution. Only caller-supplied XLSX numeric cells; cached formulas are comparison-only. Keep the typed source ledger and cell locations out of the DOCX. A source change requires a new run, not an edit of a static chart.

Plain text accepted for a data memo (`report_layout._line`, a brief's source names) enters the draft through `report_layout.literal`, except the title heading, which must equal the title to be dropped; a cell inside the `ref` range of an array formula or data table is a formula cell, a shared formula's `ref` is not read (`data_excel._formula_ranges`).

## Revision review (R15–R20)

Revision review R15–R20: [usage](../revision-review.md), [verification](../verification-revision-20261219.md). `scripts/review_revision.py` and plugin `review` only read supplied renders. Keep the runner's original text diff unchanged. Do not read paths from evidence JSON; bind source and output hashes, compare numeric chart data only with both exact drafts, and keep missing checks explicit. Versioned review details stay internal and outside Word. Page signals are not a visual pass.

`revision_scope.body` counts every shown paragraph under a body block.

## Decision memos and local release (R21–R26)

Decision memo layouts and local release R21–R26: [usage](../practical-report.md), [verification](../verification-practical-20261220.md). Keep the optional report house design scoped, paired charts in their original ordered table, and all review screens offline and internal. `reviewed-copy` must require an operator-confirmed manifest hash, the original external render and exact Word-exported PDF, not a newly rendered copy. Never send files. Use `scripts/practice_cases.py` outside the checkout for the fictional trials.
