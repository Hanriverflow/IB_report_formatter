# Verification: converted-document fixes (2026-12-08)

Four defects found on 2026-10-01, when converted term sheets and an investment memorandum (HWP and Word files turned into Markdown by an external converter) were rendered and every page was inspected. The fixes were written then against the older module layout and left uncommitted; this change ports them onto the current modules (`md_parse_text.py`, `ib_render_tables.py`, `ib_render_media.py`, `converted_md_cleaner.py`). The real documents stay outside the repository and are not named here.

## What changes

| Defect seen on 2026-10-01 | Rule now | Where |
|---|---|---|
| `2024.06` under a `년도` header printed as `2,024.06` | A financial table without spec roles reads a `date` role from a column whose lowest non-empty header cell, not spread over several columns, is exactly `년도`, `연도`, `기준월`, `기준일`, `연월`, `일자`, `날짜`, `date`, `year` or `as of` (case and spacing ignored). The column keeps its written values and is a text column, as with an explicit `date` role. Spec roles win; the parsed model keeps `column_types` empty. | `TableRenderer._column_roles`, used by the regular and term-sheet paths |
| `<sup>`/`<sub>` printed as text in paragraphs, lists and pipe cells | A balanced, attribute-free, non-empty, non-nested pair becomes superscript or subscript runs (`ScriptRun`); the text inside keeps its emphasis. Every other script tag stays text as written. | `TextParser._protect_html_scripts`, `_expand_html_scripts` |
| A lone `image` printed under a diagram | The converter's stand-in description `image` stays alt text; an unnumbered picture prints no caption for it. A numbered figure keeps its caption. | `ImageRenderer._insert_image` |
| `md-format --converted-term-sheet` left the converter banner and outline in the body, stopped the cover at a date heading, missed plain title / `Term Sheet` / date covers and a numbered heading before a diagram | Leading banners removed; outline removed only when every item is a document heading as the engine shows it and no HTML comment follows; a date-only heading right after `Term Sheet` is the cover date; title / `Term Sheet` / date paragraphs are a cover; a numbered line right before exactly one image with a destination is a chapter; every line an HTML comment touches (found as the parser finds comments) is kept as one block. Every change is reported once with its input line. | `converted_md_cleaner.py` |

Decisions made while porting (not in the September draft):

- Width measurement: only a `date` role is measured on the written text. Text and code roles keep the earlier (formatted) measure, because changing it moved the column widths of the `ib-memo` sample; that is recorded in `_cell_display_text`.
- Emphasis inside a script pair uses the existing emphasis rules. The September draft also parsed emphasis nested inside `**…**`, which would change documents without script tags; that part was not ported.
- An empty pair `<sup></sup>` stays text, so nothing disappears silently.
- Main already resolves `\<` as an escape, so `\<sup>x</sup>` shows `<sup>x</sup>` (the draft expected the backslash to stay).

## Review of the port and fixes

An independent review of the port commit `60a0b3e` ran on 2026-12-08, before the owner decided the same day that independent reviews run only on request. It found five blocking defects, six to fix and one nit; all are fixed in the commit that follows it, each with a test that fails on `60a0b3e`. No second review was run.

| Finding | Fix |
|---|---|
| 1. A raised digit (`x<sup>9</sup>`) was read as a legacy footnote mark: it took the note of a real `[^9]`, which became a `NOTEREF`; `<sup>²</sup>` stopped the render | Script runs are recorded while rendering (`collect_script_runs`, like term runs) and never read as footnote marks; only ASCII digits are. |
| 2. A `schedule` check read `10<sup>2</sup>` as `102` and passed in strict mode | The check reads a scripted amount as written, tags included, so it is reported as unreadable and strict mode rejects it, as on `origin/main`. |
| 3. `**1. Enter \<sup>2</sup> literally**` raised the `2` (and could make an escaped `@tbl-a` a field) | A numbered heading keeps the offsets of escaped `<` before script tags (`TagMarkedHeading.escaped_tags`, a subclass so other headings keep their snapshot) and restores them before its runs are judged, on the term path too. |
| 4. A term value `<sup>2</sup>` became markup in a caption | `TextParser.escape_literal` escapes script tags in inserted values. |
| 5. A comment opened in a pipe row or on an indented line was missed by the cleaner, which moved the hidden heading to the title; `<!--` in inline code swallowed the rest of the document | The cleaner takes comment ranges from the parser's own scan (`MarkdownParser.comment_line_ranges`, shared with `_strip_comments`); a block a comment touches takes every line the comment reaches and is kept. |
| 6. Nested, spaced, attributed or mismatched tags could be partly converted | Tags are matched by name on a stack; any script-like tag counts for nesting; only an outer, exact, non-nested pair converts. |
| 7. A date-only first chapter (`## 2027-03-15`) was taken as the cover date and its figure removed | A date heading continues the cover only right after a one-line `Term Sheet` paragraph or heading. |
| 8. An outline item `Loan` verified against `## Loan#` | Outline items are compared with the heading text the engine shows (a closing `#` run included); a moved title is that text too. |
| 9. A numbered line was taken as a trio title (reported kept and moved); two images or an empty destination promoted a numbered line | A numbered line is never a cover title and is reported once; promotion needs exactly one image with a destination. |
| 10. An IB cover title read from the body showed literal tags; the TOC preview kept the tags | A title or subtitle read from the body keeps its script runs (`metadata.display_runs`) on the IB cover, the general profiles' opening and the static TOC preview; frontmatter values stay plain text. |
| 11. Column roles were read again for every body row | Roles are read once per rendered table (`TableRenderer._column_roles`). |
| Nit: two banners needed two cleanups | The leading run of banners is removed at once; a second cleanup changes nothing. |

## Feedback on PR #39: chapter headings with a comment (2026-12-09)

Feedback on the pull request found that a term sheet whose only chapter heading carries a trailing comment, `## Key Terms <!-- converter note -->`, no longer converted after `md-format --converted-term-sheet`: the cleanup found no chapter, moved no cover line, and `md-to-word` rejected the document (`term-sheet title must be an explicit non-empty string`). `origin/main` converted it. The cause was the rule of finding 5 above, already in the port commit `60a0b3e`: every block a comment touched was kept unread, so the text the parser shows on the same line was never read either.

Rule now: a block a comment touches is read as the parser shows it, without its comments (`MarkdownParser.comment_spans`; the cleanup keeps the hidden columns of each line in `_Block.hidden`). Its first shown line decides a chapter; the cover and numbered-line rules read a comment block only when it starts at column 0 and shows one line. A promoted numbered line keeps its comment after the new marker, a moved or removed cover line leaves its comments in place (reported), and hidden text is never read or moved. A numbered line with a comment inside its text is kept and reported. A line a comment opens on that shows other text continues the paragraph before it, and a comment block whose last line shows text takes the lines after it, as the parser reads one paragraph (`Strictly Confidential` followed by `<!-- note --> more` was taken as the confidentiality label while the parser shows one paragraph).

Each input below has frontmatter with `prepared_by` and `disclaimer`, the cover `# 가상 발행 조건` and a table after the chapter line; it was cleaned and then converted with `md-to-word`.

| Chapter or cover line | `origin/main` | `60a0b3e`, `f730c07` | Now |
|---|---|---|---|
| A. `## Key Terms <!-- note -->` | converts | rejected: no chapter, no title | converts; heading and comment as written |
| C. `## Key Terms <!-- note` and `more -->` on the next line | converts | rejected | converts |
| E. `<!-- note --> ## Key Terms` | rejected: no chapter found | rejected | converts |
| F. `1. 개요 <!-- note -->` before the table | `## 1. 개요 <!-- note -->`; converts | rejected: no chapter found | `## 1. 개요 <!-- note -->`; converts |
| B. `# 가상 발행 조건 <!-- note -->` as the cover title, `## 1. 개요` after | title `가상 발행 조건 <!-- note -->`, shown on the cover | rejected: comment block kept, no title | title `가상 발행 조건`; `<!-- note -->` stays in the body, reported |
| D. a comment-only line before `## Key Terms` | converts | converts | converts |

### Second feedback: the same chapter line indented (2026-12-09)

Feedback on `26aab0b` found that the case above still failed with one to three spaces before it: `  ## Key Terms <!-- converter note -->` was rejected after cleanup (`term-sheet title must be an explicit non-empty string`), while `origin/main` converted it with `Key Terms` as `Heading 2`. The rule above read a chapter only in a comment block that starts at column 0, but a heading line without a comment is read up to three spaces in (`_ATX_RE`). A comment block now gives its chapter on the same terms (`_shown_heading`, `_HEADING_START_RE`): it starts up to three spaces in, and its first shown line, stripped, is the heading. Four spaces in, it is an indented block, as a line without a comment is, and never a chapter. The cover and numbered-line rules keep column 0 with or without a comment, as on `origin/main`: an indented cover title or numbered line is kept and reported either way.

Each line was tried with one to four spaces before it, cleaned and converted with `md-to-word --strict`; the cover title is `# 가상 발행 조건` at column 0 unless the line is the cover title itself.

| Line, one to three spaces in | `origin/main` | `26aab0b` | Now |
|---|---|---|---|
| A. `## Key Terms <!-- note -->` | converts | rejected: no chapter, no title | converts |
| C. `## Key Terms <!-- note` and `more -->` on the next line | converts | rejected | converts |
| E. `<!-- note --> ## Key Terms` | rejected | rejected | converts |
| `## Key Terms` without a comment | converts | converts | converts |
| `1. 개요` before a table, `**1. 개요**`, or the cover title, with or without a comment | rejected: not read | rejected: not read | rejected: not read, as before |

Four spaces in, every one of these lines is an indented block in all three versions, and the document is rejected for want of a title.

## Tests

- `tests/test_financial_date_headers.py` (9): the date column and an amount column side by side, every label with case and spacing, labels that only contain a date word, spec roles, a general profile, a group label over two amount columns with a row-spanning date header, the term-sheet path; roles read once per table; an explicit `date` role measured on its written text (narrower than the formatted measure a `text` role keeps).
- `tests/test_inline_script_html.py` (47): pairs with emphasis inside and around, both parsers; unclosed, unpaired, mismatched, attribute, spaced, nested (also with spaced or attributed inner tags), empty and escaped tags and a pair around a footnote mark stay text, with their visible text; code, link destinations and math; text without a pair produces no token; native output in a heading, paragraph, list and pipe cell; a raised `9` or `²` beside a real `[^9]`; a scripted schedule amount; escaped tags in numbered headings (plain, with a term, with `@tbl-a`) and an ATX heading; a literal term value in a caption and a note; the IB cover title and subtitle, a general opening title, a frontmatter title and the TOC preview.
- `tests/test_ib_renderer.py` (+6): the stand-in description in several spellings, a descriptive one, a numbered figure.
- `tests/test_converted_preamble.py` (89): from the draft, banner and outline, heading date, plain cover, image chapter, eight inputs that must stay, an outline with an unmatched item, a heading hidden in a comment, three comment layouts in the cover, and the rendered term sheet; for the review, the parser's comment ranges, comments opened in a pipe row and on an indented line, `<!--` in inline code, date headings that are chapters, outline items against the engine's heading text, a title with a closing `#`, numbered cover lines, image promotion, and a banner run cleaned twice; for the PR feedback, A, C, E and F cleaned and converted in strict mode (title on the cover, the chapter as `Heading 2`, no comment text in the document, a second cleanup changes nothing), a bold numbered line with a comment, B cleaned and converted, a removed cover image and confidentiality line that leave their comments, hidden text that never reaches the frontmatter, a comment inside a numbered line, a paragraph that runs on through a comment, and the cleanup's shown text against the parser's; for the second feedback, A, C and E one to three spaces in cleaned and converted in strict mode, every chapter, numbered and cover line one to three spaces in read the same with and without a comment (36 cases), and a chapter line four spaces in kept as an indented block with or without a comment.

All new tests fail on `origin/main` (`789c772`) for the behaviour they pin (checked before porting: 27 of 44 draft tests failed there). Of the 36 tests added for the review, 33 fail on the port commit `60a0b3e`; the other three pin behaviour it already had (an ATX heading's escaped tag, the visible text of a pair around a footnote mark, the width of an explicit `date` column). Of the 13 tests added for the PR feedback, 12 fail on `f730c07`; the other pins a paragraph that starts with a comment, which it already kept. Of the 42 tests added for the second feedback, 12 fail on `26aab0b` (the indented chapter lines); the other 30 pin numbered, cover and four-space lines that it already read alike with and without a comment.

## Real documents

The four converted documents from the 2026-10-01 review were rendered with `origin/main` and with this branch (non-strict, same profile), and every body paragraph compared.

| | literal `<sup>`/`<sub>` | year or period cells shown with a comma | script runs | other differences |
|---|---|---|---|---|
| term sheet A | 8 → 0 | 0 → 0 | 1 → 5 | none |
| term sheet B | 0 → 0 | 0 → 0 | 0 → 0 | none |
| investment memorandum | 56 → 0 | 27 → 0 | 7 → 35 | none |
| term sheet C | 0 → 0 | 0 → 0 | 2 → 2 | none |

After removing the tags and the year commas from the `origin/main` text (2 periods such as `2,024.06` and 25 years such as `2,023`), every paragraph is identical to the branch's. Rendering errors are identical in both: images the converter referenced but did not export (`Image could not be rendered`). The converted-term-sheet cleanup on the same files now removes the banner in all four, removes the outline in two, and finds the date, disclaimer, title or subtitle and one image chapter it missed before; each change is listed in its report.

After the review fixes the four documents were rendered and cleaned again (2026-12-09): every paragraph, run, rendering error and cleanup report line is the same as with the port commit, apart from the rendering date on the cover. None of the four holds an HTML comment; after the comment fix every paragraph, run, rendering error, cleaned text and cleanup report line is again the same, and so after the indentation fix, with the warnings too.

## Checks

- `uv run ruff check .`, `uv run ruff format --check .`, `uv run mypy .`: clean.
- `uv run pytest tests/`: 4,678 passed, 6 skipped, 1 expected failure (the recorded emphasis gap in code blocks), on Windows with Python 3.12, after the review fixes; 4,691 passed, 6 skipped, 1 expected failure after the comment fix; 4,733 passed, 6 skipped, 1 expected failure after the indentation fix.
- `tests/test_sample_snapshots.py`: all 431 snapshots unchanged, so no sample page changes and the Word page check is not needed; the `word-schema` CI job renders the same samples.
- Independent review: one, of `60a0b3e` (see Review of the port and fixes); none after the fixes. Two rounds of feedback on PR #39 found two more defects, fixed as recorded above; no review was run after those fixes.

## Known limits

- The static TOC preview formats a heading's script runs, but other inline Markdown in a heading (emphasis) still shows as written there until Word updates the TOC field, as before. The heading itself and the updated TOC are correct.
- A pair split by a link, a footnote mark or a colour span (`<sup>a[^1]</sup>`) stays text.
- The converted-term-sheet cleanup reads a comment block for the cover and numbered-line rules only when it starts at column 0 and shows one line, and for a chapter only when it starts up to three spaces in (its first shown line), as it reads lines without a comment. A comment that leaves several lines of text, or a comment block that is a list, quote, table or indented, keeps its lines as written and is reported, even where the parser would show a title or a date there. A heading the parser shows after more than one line of other text in the same block (`text <!-- a` / `--> ## Title`) is not a chapter for the cleanup.
- A date header is read only in financial tables; a general-profile table never formats `2024.06` in the first place.
