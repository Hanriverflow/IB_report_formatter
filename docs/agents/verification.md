# Verification gates

Read before you change hand-built XML, a snapshot, a property test or anything that moves a page.

## Gates

- Hand-built XML children go through `ooxml_order.insert_ordered`. The CI job `word-schema` renders every sample and fails on any OOXML-Validator error that `scripts/word_schema_exceptions.json` does not cover; see `scripts/word_schema_validation.md`. The script runs the validator only from an archive whose hash it has just verified. An exception needs a reproduction from a document saved by Word itself, and the reproduction document stays out of the repository.
- `tests/test_sample_snapshots.py` pins the parsed model and every XML part of every sample. A missing snapshot fails. Update only for an intended output change, with `uv run pytest tests/test_sample_snapshots.py --snapshot-update`, and review the diff; a snapshot change in a sample also needs the Word page check below.
- `tests/test_markdown_properties.py` holds four Hypothesis properties (visible text, cell count, literal code and escapes, strict save-or-reject). Do not shrink the generated input or loosen a comparison to pass. Its one strict `xfail` records the intended tree-value emphasis inside code blocks; a new known gap that needs an owner decision is recorded the same way, and fixing one means removing its mark. `tests/test_config_properties.py` applies the save-or-reject property to generated house and theme file content and to YAML aliases, and runs alias cases under a time limit so a conversion that never ends fails instead of hanging the run.

## Word page check

- Word QA requires a new/empty output directory. Record source/output hashes, actual/expected pages and Word version; `visualReview: pending` is not a visual pass. Inspect every page and record review against the manifest hash.
