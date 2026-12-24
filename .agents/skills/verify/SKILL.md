---
name: verify
description: Check a code change in the IB_report_formatter repository end to end, before a commit or before calling it done. Picks the checks that fit the change, renders fictional probes with the old and the new code, looks at the Word pages where Word exists, and reports what was not checked. For engine work only; to write a document use ib-document.
---

# Verify an engine change

Passing tests is where this starts, not where it ends. The result is a verdict with a list of what nobody has checked.

This skill checks and does not adjust: never edit a test, threshold, snapshot or sample here to get a pass. After a fix, start again from step 1. Use fictional probes only, in a new folder under the OS temp directory (`TMP` below).

## 1. Say what should change

1. List the change with `git status --short` (new files show only here) and `git diff BASE`, where `BASE` is `git merge-base HEAD origin/main`.
2. Read the guides that the map in `AGENTS.md` gives for those files. A change that breaks a rule there fails, whatever the tests say.
3. Before running anything, write two lines. **Should differ:** what the author claims, plus every other effect the guide implies (alignment, width, colour). **Must stay the same:** everything near it that the claim leaves out.
4. Check out the old code beside it: `git worktree add --detach TMP/base BASE`.

## 2. Choose the checks

Take every row that fits. Gates are in `docs/agents/verification.md`.

| The change touches | Run |
|---|---|
| Any Python | `ruff check .`, `ruff format --check .`, `mypy .`, and the tests for the changed module and class: `git grep -l -e module_name -e ClassName -- "tests/*.py"`, plus those its guide names |
| What a document looks like or says (parser, renderer, styles, charts, OOXML) | the row above, `tests/test_sample_snapshots.py`, `tests/test_markdown_properties.py`, steps 3 and 4 |
| Only the runner's result (`content_checks.py`, `prose_checks.py`, `numeric_checks.py`) | the first row and step 3; the DOCX must come out identical |
| `pyproject.toml`, a new module, bundles, skills | `test_module_layout.py`, `test_codex_bundle.py`, `test_plugin_bundle.py`, `test_skill_procedures.py`, `uv build` |
| Only docs or tests | the tests that changed or that read the file; skip steps 3 and 4 |

- Run the tools through `uv run`. A result from another version of ruff or mypy does not count as checked.
- When something fails, run it in `TMP/base` too. The same failure there is an existing one: report it, but it does not fail this change. A test that cannot run or fails only because a package, a font or Windows is missing is **not checked**, on either side.
- If the snapshot tests cannot run, render every `samples/**/*.md` with both codes as in step 3 and compare. Say that this stood in for them.
- Copy a new regression test into `TMP/base` and run it: it must fail there. It must also cover each case the change adds, not only the first.
- Run all of `tests/` once when the work is finished (last commit, pull request). It can take ten minutes, so start it early. For a commit on the way, leave it out and say so.
- Search README, README.ko, CHANGELOG and the guides for text the change makes untrue.

## 3. Try it on a document

1. Write two short documents and state each expected result before you look. Another profile needs its own.
   - `TMP/probe.md` uses the changed path with its edges: empty or merged cell, negative or footnoted amount, last or single row, Korean beside Latin text.
   - `TMP/same.md` holds what must stay the same: the option switched off, and input that resembles the target, such as an amount column under a header that looks like a date. It must come out with 0 parts different.
2. Render each with the old code, then with the new, in its own folders, and compare:

```sh
uv run python TMP/base/scripts/agent_render.py TMP/probe.md --output-dir TMP/old
uv run python scripts/agent_render.py TMP/probe.md --output-dir TMP/new --previous-docx TMP/old/document.docx
uv run python .agents/skills/verify/compare_docx.py TMP/old/document.docx TMP/new/document.docx
```

3. Read `text_changes`, the warnings and the check lists in `TMP/new/result.json`. `text_changes` shows wording only; alignment, colour, bold and widths appear only in `compare_docx.py` (it exits 1 when they differ; `--full` shows where). Hold every difference against the two lines from step 1. No difference where you predicted one means the probe misses the change.
4. For a rejection or a limit, also try input that must be refused, and check that no file was saved.
5. `git worktree remove --force TMP/base` when you no longer need it.

If the verdict is already FAIL, stop here and report.

## 4. Look at the pages

Needed whenever step 3 or a sample shows a difference in the DOCX. Put the rendered probe and the samples that changed in one folder and use a new output folder.

| Host | Do |
|---|---|
| Windows with Word | `powershell.exe -NoProfile -File scripts/word_visual_qa.ps1 -InputDirectory IN -OutputDirectory OUT`, then open every PNG |
| Mac with Word | `uv run python scripts/word_visual_qa_mac.py IN OUT`, then open every page of each PDF. The first run asks for permission to control Word; the user answers it |
| No Word (cloud, Linux), or Word did not answer | Word pages are **not checked**. A LibreOffice preview may show a gross break, but it uses other fonts and page breaks and never counts as a pass |

The scripts write `visualReview: pending`. That and a matching page count are not a review: only pages you opened count. Look for clipped or overlapping text, wrong fonts, split rows, a heading left alone at the foot of a page, and near-empty pages. In the report, name the pages you read and the SHA-256 of `manifest.json`.

## 5. Report

Give the verdict first, in the user's language. FAIL outranks INCOMPLETE.

- **FAIL:** a check fails that passes on the old code, a guide's rule is broken, a case missed its expected result, or something that must stay the same changed. A difference you can explain is still a failure if it is wrong. One that the claim and the guides allow but a reader may not want is a question for the owner, not a failure.
- **INCOMPLETE:** nothing failed, but a check chosen in step 2 did not run, or the DOCX changed and its Word pages were not read. Name the gap in the verdict: "INCOMPLETE: Word pages not checked".
- **PASS:** everything chosen ran and passed, and if the DOCX changed, its Word pages were read.

Then, in a few lines: what changed as predicted, each case and its result, the commands that ran with their counts, existing failures, and **not checked** with the reason and the machine that can check it. Keep that last heading even when it is empty. When Word pages are left over, give a cut-down probe and the samples that changed, so the check can be repeated on Windows or a Mac.
