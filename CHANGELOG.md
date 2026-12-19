# Changelog

All notable changes to this project are documented in this file.

## [Unreleased]

### 2026-12-20 — Fonts Word draws

- Fixed: Hangul beside Arial or Calibri (running header, disclaimer page, code blocks) is in the style's Korean font. The Latin font was written into the East Asian slot, so Word substituted Batang on a Mac.
- Fixed: no text falls through to the template theme's Cambria. The document defaults of every profile name the style's body and Korean fonts.
- Fixed: footnotes use Word's built-in `footnote text` and `footnote reference` styles: small size, single spacing, a raised number. The styles were not defined, so notes were larger than the body.
- Fixed: the contents styles are Word's built-in `toc 1` to `toc 4`, so entries keep their design when Word updates the contents. The custom `TOC 1` to `TOC 4` were never used.

### 2026-12-20 — Content check quality (P6–P10)

- Fixed: `identifier_shapes` reads a registration number whose halves are joined by a full-width hyphen (`－`) or a no-break space, and the other lists mask it.
- Fixed: the runner reads `--locked-text` and `--document-checks` files saved as EUC-KR or CP949 (Notepad's ANSI), in the draft's order after UTF-8. UTF-16 still fails its own check, with or without `charset-normalizer` installed; a file that holds a NUL byte is refused, so UTF-16 of Latin text without a byte order mark is not read as a Korean code page.
- Changed: `prose_style`'s `mixed_endings` judges each table column on its own and names the columns that mix in `columns`. A table with a label column beside a sentence column is no longer listed; a cell merged across columns is not counted.
- Added: `prose_style`'s `double_passive` reads five more stems (`열려진`, `닫혀진`, `모여진`, `바뀌어진`, `놓여진`); the plain passive (`열려 있다`) is not listed.
- Fixed: a `locked_text` finding's `locked_part` and `shown_part` no longer hold the digits of a registration number when the locked and shown wording differ inside one. The authoring skills and the READMEs now name the two fields, which say where a missing paragraph differs from the nearest one.
- Fixed: a finding's `context` (`unresolved_markers`, `office_notation`, `abbreviation_reuse`, `term_variants`, `prose_style`) no longer holds digits of a registration number when its 30 characters end inside one, or when the number holds a note mark or a zero-width character. A context is cut from the paragraph with its numbers already masked.
- Fixed: an `identifier_shapes` entry's `heading` is masked like its context, and a marker or heading whose registration number holds a note mark or a zero-width character is masked in every list.
- Fixed: `prose_style` and `term_variants` no longer quote the digits of a registration number that is partly inline code, in a `context` or in a `mixed_endings` example. They quote from the paragraph's wording with the number masked as the paragraph shows it, code included.

### 2026-12-20 — Ordinary Markdown in a report

- Fixed: in `ib-report` and `ib-memo` the short items of a numbered list are list items. They were drawn as `Heading 2` and entered the table of contents; so were indented sub-items, and the later items of a list whose first item is a sentence. A lone short numbered line (`1. 개요` with blank lines around it and no list before it) is a heading as before.
- Fixed: a callout may hold a blank quote line (`>`) and list lines. The blank line used to end the box, show a `>` in the body and start a second box titled `KEY INSIGHT`; `> - 항목` lines ran together on one line. A blank quote line is now a line break in the same box and each list line starts on its own line, with its marker as written. A labelled line (`> [주의] …`) after a blank quote line still starts a new callout.

### 2026-12-20 — Whole-project review

- Fixed: the runner reports a missing dependency as JSON again (CI on `main` had failed on this since R21–R26).
- Changed: a document names the configured Korean font on every host. A render on macOS no longer writes `Apple SD Gothic Neo` in place of the style's, theme's or institution design's font; Windows and Linux output is unchanged.
- Fixed: result cells of an array formula or data table are formula cells, not typed inputs; a stored value with a child node is refused.
- Fixed: a data memo's decision text, block cells and source names with `$`, `*`, `_`, `^` or `~` reach Word as written.
- Fixed: `checks` are validated for untagged copies too; an error in an operator's report house keeps its plain `ValueError`.
- Fixed: the revision scope protects text in nested tables, text boxes and block content controls.
- Fixed: `review_revision` and `reviewed_copy` fail as JSON on damaged evidence; the portable launcher converts without tkinter.
- Changed: dependency floors are the lowest versions the wheel ran with (python-docx 1.1.2, matplotlib 3.8, pyyaml 6.0.1).
- Added tests for each reviewed-copy gate; `AGENTS.md` lists every engine module. Plan and record: `docs/improvement-plan-20261220.md`, `docs/verification-review-20261220.md`.

### 2026-12-20 — Decision memos and local distribution (R21–R26)

- Added optional institution designs, decision blocks, paired table and chart layouts, and calculations for PF, securitization and acquisitions.
- Added Korean offline review screens and Windows data and revision workflows. Word QA can export a PDF. `reviewed-copy` copies the inspected external pair without sending it. See [the walkthrough](docs/practical-report.md).

### 2026-12-19 — Version review (R15–R20)

- Added a separate source and plugin [revision review](docs/revision-review.md) for chart data, Word grids, input dependencies, edit scopes and versioned evidence. Existing documents and the runner's `text_changes` remain unchanged.
- Added page signals to the Word QA manifest. Page flags prioritise inspection; they do not certify delivery.

### 2026-12-19 — Data-backed IB memos (R8–R14)

- Added an opt-in source and plugin workflow for three IB memo templates. The normal Markdown engine never opens a workbook. Explicit numeric cells and quoted values feed a common set of terms, checks and chart data.
- Added source and workbook hashes, date and unit checks, independent comparison slots, and verification of the two generated paragraphs in the saved DOCX. See [the usage guide](docs/data-report.md).

### 2026-12-19 — Pre-delivery safeguards (R1–R7)

- Added strict `--external` copies, omitting stored formulas and inputs in all untagged documents. The regular CLI reserves a fresh name for external copies.
- Removed implicit bank and byline text from assembled IB documents. Report `house` files support separate cover, disclosure and approval wording.
- Added `total_tolerance` and handling of explicit USD and KRW amounts; `money` columns now default to per-cell rounding bounds. Unreadable amount totals are listed even beside a valid column.
- Unresolved explicit footnotes stay literal outside strict mode; strict rejection remains in place.
- Added `delivery_readiness` and Korean `review.txt` to the authoring runner, and a basic review to the portable converter. A successful conversion is not an approval.

Whole-project audit of 2026-11-15: defects found by reading every module, each reproduced before it was fixed and each fix with a regression test. Nothing here changes a document that did not show the defect.

### Read first: what changes for existing documents
- **Strict mode rejects two more losses.** A diagram arrow that names a box that is not defined, and a table `schedule` that states `average_life` while its repayments add up to zero, are reported; they used to pass without a word.
- **`md-format` writes different text** for the inputs listed under "Formatter" below (a stray digit before a generated heading, colons inside code, backslashes and bold in generated frontmatter). It also reads a relative path as given instead of a file of the same name in the project's parent folder.
- **Removed, unused public names:** `CalloutRenderer.render_executive_summary`, `FootnoteParser.find_inline_references`, `LaTeXParser.INLINE_RE`, `LaTeXParser.extract_inline_segments`, `MarkdownParser.CODE_FENCE_PATTERN`.
- **A table whose date would be split gets other column widths.** A column that holds a spaced date (`2026. 12. 31.`, or a period such as `2026. 3. 2.~2026. 12. 31.`) and was too narrow for it is widened, and the table's other columns give the room up. Tables whose dates already fit, and tables without such dates, are unchanged. See "Dates in table columns" below.
- **Converted documents render differently** where they showed one of the four defects below: date columns of financial tables, `<sup>`/`<sub>` tags in text, an `image` caption, and `md-format --converted-term-sheet` covers.

### Converted documents (fixes from the 2026-10-01 review of converted term sheets and an investment memorandum)
- A financial table without column roles reads a column whose lowest header cell is exactly `년도`, `연도`, `기준월`, `기준일`, `연월`, `일자`, `날짜`, `date`, `year` or `as of` as a `date` column: `2024.06` stays `2024.06` (it showed `2,024.06`) and the column is left-aligned. A header over several columns never decides; spec roles win; the parsed model is unchanged.
- A balanced `<sup>…</sup>` or `<sub>…</sub>` pair without attributes in text, headings, lists and pipe-table cells becomes superscript or subscript (the tags printed as text). Every other script tag stays text as written, and a nested, spaced, attributed or mismatched tag keeps the tags inside it as text too. An escaped `\<sup>` stays text in numbered headings as in other headings, and a term value holding script tags stays text where it is inserted (captions, notes). A raised digit is never taken for a footnote mark (`x<sup>9</sup>` beside `[^9]` stays an exponent), and a `schedule` amount written with script tags is reported as unreadable (strict mode rejects it) instead of being read as its digits. A cover, opening title or table-of-contents preview whose title comes from the body's heading shows the raised or lowered text; frontmatter titles stay plain text.
- A picture whose description is the converter's stand-in `image` keeps it as alt text but no longer prints it as a caption; a numbered figure keeps its caption.
- `md-format --converted-term-sheet` removes the leading `[포맷: DOCX|HWP|HWPX | …]` banners, and the `문서 구조:` outline after them only when every item is a document heading as the engine shows it; it reads a date-only heading (`### 2027. 03. 15`) right after `Term Sheet` as the cover date (anywhere else it is a chapter and keeps its figure), reads three plain paragraphs title / `Term Sheet` / date as a cover (never a numbered line as the title), makes a numbered line right before exactly one image with a destination a chapter heading, and reads a line an HTML comment touches as the parser shows it, without the comment, finding comments as the parser does (a comment opened in a table row or on an indented line hid a heading that was taken as the title; `<!--` in inline code is not a comment). `<!-- note --> ## Key Terms` now ends the cover like `## Key Terms <!-- note -->`, also up to three spaces in, `1. 개요 <!-- note -->` before a table becomes `## 1. 개요 <!-- note -->`, and a cover title with a trailing comment moves without it (the comment went into the title and showed on the cover); the comment stays in the body and is reported. Hidden text is never read or moved. Every change is reported once with its input line, and a second run changes nothing.

### Markdown reading
- Escaped punctuation in a callout stays literal, as in a paragraph: `> \*literal\*` shows `*literal*` (it showed italic `literal`). A callout whose first line is a label followed by `<br>` no longer drops the text after the `<br>`.
- HTML table cells are literal: a reference-style link (`[x]`) in a cell is not expanded, a `[x]: target` line in a table defines nothing, and a `[^n]: text` line in a cell stays cell text (it is still reported as an undefined footnote, like any `[^n]` in an HTML cell).
- `<table>` and `</table>` inside a quoted attribute value or an HTML comment no longer end or open a table; `<table data-note="</table>">` used to be dropped. A quote opens an attribute value only right after `=`. The converted-term-sheet cleaner reads tags and table boundaries the same way.
- An inline code span that continues on the next line keeps its `<br>`, its trailing backslash and its inner spacing.
- With charts off, a closed chart fence keeps its trailing spaces and blank lines in the code panel, like any closed code fence.
- A diagram arrow to or from an undefined box is reported (`Diagram arrow 'a' -> 'bb' names a box that is not defined; the arrow is not drawn`); strict mode rejects the document.
- Reference-link preprocessing restores its protected text in one pass (8,000 code spans and escapes: 2.4 s to 0.4 s); the result is unchanged.

### Tables, code, diagrams and charts
- In a percent, bps or multiple column an amount split across formatting gets its unit once, after the amount: `**12**.5` shows `12.5%` (it showed `12%.5`), and a unit already written is not doubled. A split amount gets the same thousands separators as an unsplit one, each run keeping its own formatting. When that would change its digits (leading zeros, full-width digits) the amount keeps its written text and a rendering warning says so; the warning never rejects.
- A fenced code block uses the theme's `CODE_FONT`, as inline code already did. The default is still Consolas.
- A flow diagram picture is at most the printable width of the page; a body at least 6 in wide still gets a 6 in picture.
- A standard-style stacked bar whose stack total is beyond the float range is drawn instead of falling back to its code panel.
- Rendering a long table no longer rebuilds python-docx's row list for every row, so its time no longer grows with the square of the row count; `document.xml` is byte-identical.

### Numeric checks and `docx-audit`
- Table `schedule`: a stated `average_life` with repayments that add up to zero is reported as not workable. The last-balance check judges the balance carried over blank cells, so a complete schedule whose last balance cell is blank is no longer rejected; one that does not reach zero is still reported, by the message that its repayments do not add up to the principal.
- `docx-audit` compares tabs, line breaks, symbols and objects when it checks a cross-reference's cached text against its target; a stale reference that differed only in those was missed.

### Unresolved markers in the runner's result (hangeul-gosu review H1)
- `scripts/agent_render.py` (and the plugin's `render`) adds `unresolved_markers` to `result.json`: every `[확인 필요: …]` (also `[… 확인 필요]`), `[… 확인]` and run of two or more `○` a reader sees in the rendered document, with its part (`body`, `footnotes`, `endnotes`, `header`, `footer`), the last heading before it and up to 30 characters of text on each side. It never changes `ok`, the status or the document; `docx-audit`'s own report is unchanged (owner decision HD3: content checks stay in the runner's result).
- The text is read as Word shows it (owner decision 2026-12-09): an escaped `\[확인 필요: …\]` and a marker split by emphasis are listed as they read. Code panels, inline code (runs in the code font, unless a style of the document uses that font), field instructions, the table of contents, hidden, deleted and moved-away text, alt text and text inside pictures are not read. A marker repeated in the headers or footers of several sections is listed once.

### Office-letter notation and defined short names in the runner's result (hangeul-gosu review H3, H4)
- New engine module `content_checks.py` holds the content checks the runner lists; `unresolved_markers` moved there from `docx_audit`, which keeps structural checks only.
- `office_notation` (office letters only): dates in digits not written `2026. 3. 2.` (the year-less second date of a period too; digits and marks of any width), dates spelled with 년·월·일 in a letter that also writes dates in digits, a tilde spaced after a date (its weekday included) or a time, `오전`/`오후`/AM/PM/`P.M.` and one-digit-hour times (`반` is 30 minutes, also before `까지만`, `입니다` or `이오니`; the end of a range from a morning or afternoon time is the first clock time not before its start, so `오후 7:00~10:00` ends at 22:00, or has no form when it would end the next day), amounts after `금`/`일금` (also in several units, `금 1억 2천5백만원`) without their Hangul reading in parentheses or with a reading of another value or one that cannot be read (a note such as `(오만원권 1매)` is no reading), and paragraphs starting `첨부`/`별첨` with a colon. Each finding has its rule, text, expected form and reason. Quarters, weeks and rounds (`2025. 3/4분기`, `2026. 3·4분기`, `2026. 3·4분기별`, `2026. 10. 2주차`), item and version numbers around a tilde (`1. ~ 3.`), map scales, fine dust (`PM10`, `PM10 시도`), the `일` of `1일 금` and the weekday `금` are not listed. The rules follow the public 「행정업무운영 편람」 and are written anew.
- `abbreviation_reuse` (every profile): a long name written again, followed by a particle, after the sentence where `(이하 “X”)` gave it a short name. Names in quotation marks or 「」 (`「…에 관한 법률」`), Latin names with words in parentheses (`Holdings (Hong Kong) Limited`), lead-ins such as `이하 본 계약에서`, text of up to 80 characters before `이하` (its parentheses, such as a building and unit in an address, included) and verb forms such as `라 합니다` are read, and a party's role before the name (`위탁자 …`) is dropped. A comma that ends a clause (`이에 따라,`, `이 경우,`, `지급하고,`) and the end of a date (`2026년 12월 10일`) start a name as a particle does; a duration (`90일 이상 연체채권`) and a dated document (`2026년 12월 10일자 대출약정서`) are part of it. A role after `겸` (`위탁자 겸 수익자 …`) is dropped too. Items joined by `와`/`과`, `및/또는` or a list comma, a short name for several items (`총칭하여`), a common noun after a particle, a connective or a date (`(이하 “X”)는 토지`, `따라 대출금`, `수익증권`, `자금관리은행`), a quoted phrase before a common noun (`“가나다 타워” 신축사업`), a phrase that continues another definition (`(이하 “X”) 소유 토지`), `○○`, a legal form alone, a date (also with its weekday), an amount (also in another currency, in units such as `금 1억 2천5백만원`, or with its reading) or a name of more than 60 characters define nothing. A reuse may differ in spacing or hold a zero-width space; a compound (`대출약정금액`, `사업시행계획인가`), a name alone in a cell or after a label (`예금주: …`) is not listed.
- Neither changes `ok`, the status or the document, and `docx-audit`'s report is unchanged. A check that raises is recorded in `content_check_errors` and leaves `ok` alone; both checks run in linear time on long input, also on a run with many line breaks or a document with many code panels. All three content checks (`unresolved_markers` too) read a footnote referenced again (a `NOTEREF` field) as a note mark, like its first reference, and read decomposed Hangul (conjoining jamo, as in text from macOS files or PDF extraction) as the syllables Word draws; `unresolved_markers` also lists a marker in full-width brackets (`［확인 필요: …］`) and no longer slows down on an unclosed `[` before many `확인 필요` or on a header or footer of many different markers.

### Totals rows in the runner's result (hangeul-gosu review, owner decision HD2)
- `result.json` gains `table_totals` and `table_totals_checked`. Each row a table spec names in `total_rows` is compared, column by column, with the sum of the body rows after the totals row before it. Rows in `subtotal_rows` are not added, unless no other row of that range states an amount in the column. The list holds a total that differs from its sum (`mismatch`: the stated total, the sum, the difference, the allowed difference and the rows added), a cell with digits that is not one number or not in the unit of the total (`unreadable`; that total is not compared) and a listed row that cannot be a sum (`not_a_sum`: no amount in the row, no row to add, or no amount above it). Each entry gives the table's number, caption and unit, the heading before it, the row's label and the column's header.
- Amounts are read as displayed, after term substitution, from the parsed table cells: `(200)`, `△300`, `약 1,000`, `10억원` beside `5,000만원`. A blank cell, a dash, text without digits and a merged cell state nothing. Columns with the role `text`, `code`, `date`, `percent`, `bps` or `multiple`, and cells written as a ratio (`8.3%`, `25bp`), are not added. The sum may differ from the total by one display step for each number added, since every number shown is rounded. No row is found by a label such as `합계`.
- Neither key changes `ok`, the status, strict mode or the document; an error in the check is recorded in `content_check_errors`. The repository's samples list nothing.

### Fixes found by measuring the new checks (2026-12-10)
Plan and measurements: `docs/improvement-plan-20261210.md` (P1–P3). Output documents are unchanged.
- **A footnote mark beside an amount is no longer read into it.** `200[^1]` was read as 2001: the mark's run holds the note's number. In `table_totals` a correct total was listed as a mismatch and the wrong total 3,001 passed as checked; in the `schedule` check (also before this release) a consistent schedule with a footnoted amount got warnings and was rejected in strict mode. Both checks now leave the mark out. A `^…^` or `~…~` run beside an amount (`400^2^`) is reported as unreadable instead of being read as 4002.
- **Registration numbers are masked in every list that quotes the document.** `identifier_shapes` masked a number, but a marker's context, a changed paragraph, the paragraph nearest to locked wording and the other contexts repeated it in full. The runner now masks those lists before it writes or returns the result; comparisons still read the text as shown, and a change inside a number is reported with both paragraphs masked.
- The pagination changes below now have a verification record with the Word page check: `docs/verification-pagination-20261210.md` (18 samples, page counts unchanged, 35 of 45 pages pixel-identical, the 10 changed pages inspected).

### Resident registration numbers in the runner's result (hangeul-gosu review H11)
Output documents are unchanged. Verification: `docs/verification-identifier-shapes-20261210.md`.
- `identifier_shapes` lists every resident registration number and foreigner registration number the rendered document shows (body, notes, headers, footers; code too), with its part, heading and context. Owner decision HD7: these numbers only. Phone numbers, e-mail addresses, bank accounts and addresses stand in letters and term sheets by right and are not listed.
- A number is told from other numbers by its date, its seventh digit (1 to 8) and its check digit. A corporate registration number, which has the same shape, has another check digit and is not listed; a number that passes both checks is listed with `also_corporate`. A number of a birth from October 2020 on has no check digit and is listed as `check: none`.
- The result never repeats a number: `masked` and `context` keep its first two digits and its shape (`90****-*******`). The list never changes `ok`, and the document is written as given.

### Fonts a document names, in the runner's result (hangeul-gosu review H15)
Output documents are unchanged. Verification: `docs/verification-fonts-used-20261210.md`.
- `fonts_used` lists every font the rendered document names, most used first: `runs` (runs of the body, notes, headers and footers that name it themselves) and `definitions` (document defaults, styles in use and numbering levels). A recipient's computer replaces a font it does not have, which moves lines and pages; the list says which fonts are needed, not which the recipient has. Styles no paragraph, run or table uses are not counted, and a theme font is given by the name the theme gives it.

### Genre-neutral prose points in the runner's result (hangeul-gosu review H5)
Output documents are unchanged. Verification: `docs/verification-prose-style-20261210.md`.
- The runner's result gains `prose_style` (new module `prose_checks.py`): a closed set of wording points that hold for any Korean business document, each with its rule, text, part, heading, context and reason. Rules: a double passive (`운영되어지며`), `~에 있어서` and `~을 필요로 하다`, a dash or an exclamation mark in a sentence, an emoji, `단순한 A가 아니라 B`, and a table whose cells end both as sentences (`~한다.`) and as nominal phrases (`~함`).
- It is advice for an author to judge: it never changes `ok`, the status or the document. Rules drawn from one genre's word counts are not taken (owner decision HD5), nor `천원 → 천 원`, which contradicts the amount units of financial documents.
- Not read: code, quoted text (`“”`, `""`, `「」`, `『』`), a paragraph a line of `--locked-text` holds whole, and a term sheet's house wording. A dash after a paragraph's label (`① 집금 단계 — …`) is not listed. No repository sample is listed.
- The DOCX output converter fills a caller's `house_texts` list with the house wording it wrote, as it fills `render_warnings`.

### Declared term groups and required items in the runner's result (hangeul-gosu review H12, H13)
Output documents are unchanged. Verification: `docs/verification-declared-checks-20261210.md`.
- The runner (and the plugin launcher) take `--document-checks`, a JSON object with `term_groups` and `required`, either or both. Only what the file declares is read; nothing is inferred from the text.
- `term_groups` maps a group's name to the expressions an author has decided are one thing (`{"대출약정": ["대출약정", "대출 약정", "여신약정"]}`). `term_variants` lists each group of which the document shows two or more, with each expression's count and the part, heading and context of its first place. Runs of whitespace are one space, code is not read, an expression is counted inside a longer word too, and where two of a group start together the longer is read.
- `required` lists expressions the document must show, or `{"name": …, "any": […]}` when any one of several will do. `required_items` lists the items no shown paragraph holds, whitespace aside. That the words are shown says nothing of whether the clause is right.
- Each entry has a `status` (`not_requested`, `not_declared`, `checked`, `failed`). Neither changes `ok`; a declaration of the wrong shape, an unknown key or a key written twice fails only the entries concerned and is recorded in `content_check_errors`. Limits: 200 groups, 2 to 20 expressions a group, 60 characters an expression, 500 required items.
- Both skills gain a "Declared checks" section.

### Authoring skills: a procedure for each kind of request, and a handoff note (hangeul-gosu review H14)
Instructions only; the engine and its output are unchanged. Verification: `docs/verification-skill-procedures-20261210.md`.
- Both `ib-document` skills (`skills/` for the installed plugin, `.agents/skills/` for a source checkout) now tell the host to decide first which of four requests it has: author from source, convert only, revise part of a draft, or check only. Each has what to do and what not to do: a conversion does not rewrite the text, a revision does not touch a paragraph outside the request (a typo there is listed as a suggestion), a check does not edit the draft.
- When instructions disagree the order is: the user's words, the house file, template or example the user supplied, the profile's conventions, the skill's defaults.
- "Revise part of a draft" uses the runner's `--previous-docx` and `--locked-text`: every entry of `text_changes` must be a change that was asked for, and a `missing` entry of `locked_text` is restored unless the user asked for it.
- Every delivery ends with a handoff note of four lists: changed, to decide, to fill, not touched. The structure review also reports `render_warnings`, and asks the user before delivering a document with a photo-location warning.

### Changes between two renders and locked wording in the runner's result (hangeul-gosu review H6)
Output documents are unchanged. Verification: `docs/verification-revision-checks-20261210.md`.
- `scripts/agent_render.py` (and the plugin launcher) take `--previous-docx`: the result's `text_changes` lists where the shown text of the new document differs from an earlier DOCX, by part (body, notes, headers, footers) and paragraph: `changed`, `added` and `removed` stretches with the paragraphs before and after, the last heading and, where one paragraph replaces one, the characters that differ. Formatting, pictures and the table of contents are not compared; spacing inside a paragraph and code are. A paragraph moved elsewhere is one removal and one addition.
- `--locked-text` takes a UTF-8 text file of paragraphs that must be shown as written, one a line: `locked_text` lists those no shown paragraph holds (`missing`, with the nearest paragraph and what differs), whitespace aside. A line of fewer than 8 characters is not checked and is listed as `too_short`; at most 2,000 lines are taken.
- Each entry has a `status` (`not_requested`; `compared` or `checked`; `failed`), so an empty list is never read as a comparison that found nothing. Neither changes `ok`, the status or the document; a file that cannot be read fails only its own check and is recorded in `content_check_errors`. The earlier DOCX goes through `docx-audit`'s XML safety check before it is opened.
- Paragraphs are matched on those that occur once in both documents instead of with `difflib`: 400,000 paragraphs are compared in half a second, where `difflib` needed 143 seconds for 16,000.

### Photos that say where they were taken are reported (hangeul-gosu review H10)
Output documents are unchanged. Verification: `docs/verification-photo-location-20261210.md`.
- A photo's EXIF GPS block is shown nowhere in Word, but the DOCX stores the image file as given, so everyone who receives the document can read where the photo was taken. An author image (file, Base64 or `data:`; block or inside a paragraph, list or table cell) whose file holds a latitude or a longitude now adds one rendering warning per picture: `IBDocumentRenderer.warnings`, the log, and `render_warnings` in the runner's result. It names the file's last name (or `embedded image`) and the picture's Word name, never the coordinates or a folder path.
- The warning never rejects, strict or not, and the picture is stored exactly as before (owner decision HD6: warn first; removing the data on insertion would change output and is a separate decision). To clear it, save the image without its EXIF block before converting.
- JPEG, PNG (`eXIf`) and TIFF files are read, their structure only. Location written only as XMP, a GPS block with no latitude or longitude, a term-sheet house logo and other photo data (device, time) are not reported.

### Dates in table columns (hangeul-gosu review H2; output changes)
- Word breaks a line at any space, so a date written `2026. 12. 31.` in a narrow table column was split between its numbers, and a period of two dates was drawn on three lines. The characters stay as written (owner decision HD1: no no-break spaces are inserted). Instead the column gets room for its widest spaced date, in the body size, or in the bold header size for a header cell. A period of two dates joined by a tilde is measured whole; a tilde with a space beside it lets Word break between the two dates, so each is measured on its own.
- When the section cannot hold the periods, each single date is given room; when it cannot hold those either, the table is drawn as before. A table is laid out again only when a column would be narrower than its date requires, so no repository sample changes. Cells merged across columns require nothing. In a term-sheet grid table that does not fit on single lines the dates are required together with the header words, when the section holds both.
- The other columns become narrower, so their text can take more lines. Dates in running text and dates written with 년·월·일 are not covered.

### Formatter (`md-format`, `--format`)
- A generated major heading no longer leaves the first digit of its number behind (`1. Overview` became `1` and `## 1. Overview`).
- Light formatting (more than 20 line breaks) leaves YAML frontmatter and fenced code unchanged; it used to add a space after colons inside them.
- Generated frontmatter escapes backslashes (`C:\temp` in a title was read back with a tab), shows bold text without its `**` and equations as written (a title could read `__BOLD_0__`), and text that merely looks like a placeholder is kept. A block equation between two dollar amounts on one line is no longer replaced by a placeholder.
- The label-spacing rule works within a line only; `작성일:` followed by a value on the next line is no longer joined to it.
- `md-format a/report.md` reads that file. A bare name is looked up in the working directory first, as `md-to-word` does, and a missing file is named as it was given.
- DeepResearch citations are numbered after the footnotes the text already has, so a generated `[^1]` no longer replaces the author's.

### Command line, registry and saving
- Known and not changed: `md-to-word <folder> --batch --format` (or `--deepresearch-cleaner`) writes `<name>_formatted.md` / `<name>_cleaned.md` beside each input and replaces a file of that name, even when that file is another input of the batch. Keep documents with such names out of a batch folder.
- The converter registry parses with `RenderOptions.profile` when no `profile` argument is given, as the command line does, so one options object can be used for parsing and rendering.
- Stream format detection no longer calls text "unknown" when its 8,192-byte sample ends inside a multi-byte character.
- Saving a new DOCX no longer changes the process umask to read it. The portable converter reserves its output name by creating it, so two windows saving the same name into one folder keep both results.

### Distribution and repository
- The plugin moves from **0.2.0** to **0.3.0**, because the engine and the skills it carries changed after 2.0.0-beta.2 (the runner's content checks, the date column widths, the photo-location warning and the pagination above). A host compares the manifest version, not the commit it was built from: `claude plugin update` answers "already at the latest version" while that number stands still, so an installation keeps running the earlier code. No distribution asset is built for 0.3.0; the engine and package metadata stay **2.0.0 (Beta)**.
- The Codex source ZIP ships `samples/qa/`, and the sdist ships the documents its READMEs link (`docs/start-here.md`, `docs/codex-start.html`, `docs/plugin-guide.md`, `docs/pr-consolidation-20260926.md`, `docs/verification-20261110.md`, `docs/verification-office-letter-20261114.md`, `scripts/word_schema_validation.md`); the ZIP gains the last three too.
- The five historical planning files (`plan.md`, `plan_upgrade.md`, `next_step.md`, `roadmap.md`, `git_checklist.md`) moved to `docs/archive/`. They are not shipped.
- Tests: tests that could not fail now can, comparisons of two renders no longer depend on the clock, and test data uses fictional names only.

### Pagination and caption style (2026-11-25; output changes)
These were moved into the engine from a post-processing step that a 25-page report needed.
- **Page-break separators** (`## ---`, or `---` with `layout: separator_mode: page-break`) no longer leave a paragraph that holds only a page break. When a paragraph follows, it gets "page break before" and the separator's bookmark. The separator paragraph is removed, together with an empty engine spacer right before it (for example the one after a table). A break that landed at the foot of a page used to leave a blank page. A separator followed by a table, another page break, a section break or the end of the document keeps its break. Cover, contents, disclaimer and section breaks are unchanged.
- **Short tables stay on one page.** In a table of at most `SHORT_TABLE_MAX_ROWS` (7) rows, header rows included, every paragraph of every row except the last keeps with the next. Word moves the table to the next page whole instead of splitting it. Longer tables are unchanged. Applies to every profile.
- **Figure captions are upright.** Hangul has no italic face, so Word only slanted the glyphs. Table captions were already upright.
- **`참고` and `NOTE` callouts have no icon.** `ℹ` fell back to a symbol font and showed as a boxed "i". The other callout icons are unchanged.
- `skills/ib-document/SKILL.md` gains a visual review checklist.

## [2.0.0-beta.2] - 2026-11-15

Second public distribution prerelease, published on 2026-11-15 as the GitHub prerelease `v2.0.0-beta.2`. Like beta.1, it is not financial or legal approval or a guarantee of page layout. Changes since 2.0.0-beta.1 (PRs #23 to #35). As with beta.1, the release tag `v2.0.0-beta.2` identifies the delivery set and engine/package metadata stays **2.0.0 (Beta)**. The plugin moves from **0.1.0** to **0.2.0**, because the engine, skills and runtime launcher it carries changed. Verification: `docs/verification-20261110.md` and the records named in each section below.

### Read first: what changes for existing documents
- **Charts look different.** A document with `charts: true` now draws its charts in an IB/consulting style (`chart_style: standard`): one accent colour with greys, values on the bars, the legend above, title and subtitle above and note and source below as Word paragraphs. To keep the earlier look, write `chart_style: classic` in the frontmatter (API: `RenderOptions(chart_style="classic")`); this keeps `bar`, `line` and `waterfall` charts that use only the earlier keys exactly as before. A value with no clear place in the picture is left out rather than drawn over something else, and every value left out is named in a warning (the CLI prints it; the plugin's `result.json` lists it under `render_warnings`); this is never a rejection. Numbers in standard charts round a 5 away from zero, as a spreadsheet does. Details under "Charts in the IB/consulting style" below.
- **Images and logos load only from allowed folders.** A path outside the Markdown file's folder is reported as `[asset_outside_root]`: strict mode rejects the conversion; otherwise body images become `[Image: …]` placeholders and a term-sheet logo is omitted, with a warning. Add folders with `--asset-root`, or copy the files next to the Markdown. The plugin and the Windows converter have no such option: copy images, the house file and its logo into the job folder.
- **Input limits** (input size, table cells, list depth, image bytes and pixels) stop a conversion in every mode.
- **More inputs are rejected.** Strict mode rejects table and figure references that do not resolve and, in the Markdown body, characters XML cannot hold. YAML that refers to itself through an alias or whose aliases expand to too much content is rejected in both modes in house and theme files and in frontmatter that has a declared key (`profile`, `layout`, `tables`, `sender`, `charts`, `preset`, `house`, `terms` or `confirmation`). Frontmatter without such a key is not rejected: simple `key: value` lines are read one by one, and any other block stays in the document as text.
- **Other appearance changes:** IB body text is left-aligned and Korean/Latin auto-spacing is off in the IB profiles; office-letter attachments and item symbols follow the administrative handbook; frontmatter `version` appears in the page header, except in office letters (term sheets show it in the footer); `status: draft` adds a removable DRAFT watermark; File > Info shows the document's own title instead of python-docx's values.
- **Markdown reading:** a `+ ` line is a bullet item, `#####` and `######` are headings (level 4 style), a backslash escapes every ASCII punctuation character (not in code, link destinations or text between dollar signs), a closed code fence keeps its text exactly, and headings keep the characters of code spans and escaped punctuation. Fixed: Word no longer breaks a Korean word after `㈜` or a closing `」`, and a title written as `Document` or `IB Report` is kept as the document title (term sheets reject these two titles). Details under "Fixes", "Korean typesetting" and "Document properties and DRAFT marking" below.
- **Fixed:** a document that references one footnote more than once now opens in Word, and blank list items or anchor-led table and quote lines no longer keep a conversion from finishing.
- **Distribution:** the Windows converter and the Codex source kit keep the engine version in their file names, so their beta.2 assets have the same names as beta.1's (`…-2.0.0.zip`); tell them apart by the release tag and SHA-256. The plugin files become `ib-report-formatter-plugin-0.2.0.zip` / `.plugin`.

### Charts in the IB/consulting style (roadmap E10)
Existing documents with `charts: true` change appearance. Owner decisions 2026-11-14. Verification: `docs/verification-charts-20261114.md`.
- **Changed appearance:** charts are drawn in an IB/consulting style by default (`chart_style: standard`): the theme's primary colour as the one accent with greys, values on the bars instead of a value axis (a line chart keeps a value axis), a zero baseline without a frame, the legend above the plot (one row, more when the names need them), line names and last values at the line ends, hatched decreases, and tones chosen so that series stay apart when printed in black and white. Pictures are 2.9 in high instead of 3.2 in (horizontal charts by their rows) and flush left.
- **Changed appearance:** the chart title and subtitle are Word paragraphs above the picture and the note and source Word paragraphs below it, kept on the picture's page. Without `subtitle`, the `y_label` or `unit` is shown there as written. The words before the note and source follow the profile (`Note`/`Source` in the IB profiles, `주`/`자료` in the general profiles and `mono`), as does a waterfall's default total label (`Total`/`합계`; it was always `Total`). Theme keys `CHART_NOTE_LABEL`, `CHART_SOURCE_LABEL`, `CHART_TOTAL_LABEL`.
- `chart_style: classic` (frontmatter or `RenderOptions(chart_style=...)`) keeps the earlier drawing and document XML for `bar`, `line` and `waterfall` charts that use only the earlier keys; a chart with a newer type or key is drawn in the standard style. An invalid `chart_style` is rejected in both modes.
- New types `stacked_bar` (up to four series, no negatives), `bar_line` (bars and `axis: right` lines), `range` (`low`/`high`, football field or rate band) and `hbar` (written order). New keys `subtitle`, `note`, `highlight`, `accent_series`, `reference`, `totals`, `start_total`, `show_overlap`, `right_number_format`, each only on the types it applies to; anything else is a chart specification error (strict rejects, non-strict keeps the code panel). Stack totals are written only with `totals: true`. Values are never rescaled.
- More than four compared series draw with a rendering warning (`IBDocumentRenderer.warnings`), not a rejection.
- A `@tbl-…`/`@fig-…` in a chart's title, subtitle, note or source stays text and is reported in both styles (with `chart_style: classic` too, where the title and source are drawn into the picture); strict mode rejects. Chart texts are plain text, not Markdown.
- Every number a chart writes is drawn only where it is whole inside the picture, clear of every other text, clear of every bar it is not written in and of every line, point marker, reference line and zero line, and on its own mark, which is the nearest to its centre with bars and plotted points taken together (no other mark of the same kind nearer by more than 3 pt, and its own nearer by at least 3 pt than every mark of the other kind and than another series' point of the same category, which is a rival also on the value's own spot unless both are written with the same text: that number is written once for both; in `hbar` and `range` charts the value's centre lies within its own row instead, an approved exception), with nothing in the band between a value written outside its mark and that mark (no other bar, line, point marker or reference line; of the value's own series' line only the two pieces that meet at its own point are not counted); otherwise it is left out and named in a rendering warning. None is cut off, misplaced or dropped silently, and no further place or leader line is tried, so crowded charts lose values. A small stacked segment's value is written beside its own bar only with its centre within its own segment's height, not level with another value beside that bar and not as high as a whole other segment of the bar. A line-end name is nearest to the end of its own line. Line-end names are spread inside the picture, broken at 40 % of its width, and a line chart with many series is taller; a line or reference line left without its name gets a warning that says so. A value with no room is listed in one warning per chart, which is logged (the CLI prints it) and returned in `render_warnings` (never a rejection). Long legend and category names are broken into lines.
- **Rounding in the standard style (owner decision 2026-11-14):** every number in a standard chart's picture (values, totals, line ends, reference values, value-axis numbers) rounds a 5 away from zero, as a spreadsheet's `ROUND` does, on the decimal as written: `4.125` as `',.2f'` is `4.13`, `2.5` as `',.0f'` is `3`, `2.675` as `'.2f'` is `2.68`. The decimal places of each format, the scale, thousands separators and parentheses are unchanged. `chart_style: classic` keeps the earlier rounding (a 5 to the even digit, on the binary number: `4.12`, `2`, `2.67`). Stack and waterfall totals are the exact sums of the numbers as written, rounded once (`[0.3, -0.1, -0.2]` totals `0`), and a negative amount that rounds to zero is written without parentheses.
- In the standard style a line chart's value axis writes a number only where its text, read as a decimal, is exactly the tick's position and no other tick has the same text (ticks at 1.5 and 2.5 are no longer written `2` and `2`, and a tick at 1,000,000,000.5 is not written `1,000,000,001`), a `$` in a name never starts mathematical notation, finite values near the largest number a computer holds are drawn instead of failing, a horizontal bar chart of zeros writes its zeros, and matplotlib's "Tight layout not applied" warning no longer reaches the command line.
- A standard chart's picture is at most the page body's height less 1.1 in (for its title, subtitle, note and source); a taller one is narrowed in proportion, and it is never taller than the body itself however short the body is.
- With charts off (frontmatter, `--no-charts` or the API option) a chart block is a code block in every respect: its `id` is not checked, numbers nothing and is no reference target, so such a document converts exactly as it did before chart IDs existed, and a `@fig-…` naming that chart is reported like any reference to an unknown ID. `MarkdownParser` and `parse_markdown_file` take an optional `charts` argument for callers that know the setting. A caller who overrides the chart setting passes the same setting to the parser, as with the profile. Where the settings differ, the parser's record of the other reading is kept on the model object alone (`copy.deepcopy` and pickle keep it; a model made with `dataclasses.replace` has none and is drawn as given): a render with the parser's setting, or of a model without a record, draws the model it is given; a render with the other setting draws the other reading, whole, when the model is equal in value to its copy as parsed, and otherwise draws the model it is given with one diagnostic for the document (`The document was changed after it was parsed with charts off; …`), which strict mode rejects.
- Chart numbers: `id: fig-…` in a chart block (with a `title`) numbers the chart as a figure in its title line (`그림 2. …`), shared with numbered images, and `@fig-…` references it. A chart that is not drawn gets no number and its references are reported. Charts without an ID are unchanged.
- New sample `samples/qa/charts-dcm.md`; the snapshot corpus adds it and a `chart_style: classic` run of `samples/qa/charts.md`.

### Fixed: documents that never finished parsing
- A list marker followed only by whitespace (two or more spaces, tabs, U+3000 or other Unicode spaces: `1.   `, `-  `, `*\t\t`) or only by HTML anchors (`- <a id="x"></a>`) kept the conversion from ever finishing, in every profile. Such a line now reads as text, the marker itself, exactly as `1. ` and `- ` already did: a paragraph on its own, or the soft-wrapped end of the item or paragraph before it.
- A table or quote line led by HTML anchors (`<a id="x"></a>| a |`, `<a id="x"></a>> 인용`, also `><a id="x"></a> 인용`) had the same effect. It now reads as the same line without the leading anchors: they are dropped, as before a paragraph, and everything after the `|` or `>` stays as written, code included. Right after a table or quote, such a line continues it, as the line without the anchors does.
- Documents that finished before are unchanged; no sample output changed. If a parsing pass ever consumes no line again, the conversion stops with an error naming the line instead of running forever. Verification: `docs/verification-list-marker-hang-20261114.md`.

### Images without alt text are reported (roadmap E9, alt text only)
Output documents are unchanged. Verification: `docs/verification-alt-text-warning-20261114.md`.
- An author image inserted without a description (`![](a.png)`, `<img>` without `alt`, a blank description, Base64 and `data:` images, block or inside a paragraph, list or table cell) adds one rendering warning per picture: `IBDocumentRenderer.warnings` and the log. It names the file actually loaded (or `embedded image`) and the picture's Word name (`Picture 3`), never a folder path (percent-encoded or not) or the image data. It never rejects, in strict mode either.
- Equations, diagrams and logos are drawn by the engine and have no description an author can write; they add no rendering warning. Charts always have one (their title, or `Chart N`).
- `docx-audit` adds a warning, never an issue, for each picture in the main body whose alt text is missing or blank, unless Word marks it as decorative. It cannot tell who made a picture, so engine-drawn equations, diagrams and logos are reported there too.
- `scripts/agent_render.py` adds `render_warnings` to `result.json`: the renderer's warnings, including the split-amount warnings of explicit negative styles, which did not reach it before. They never change `ok`. The registry's DOCX output converter takes a `render_warnings` list for this.
- Colour-contrast diagnostics (the other half of roadmap E9) are not included.

### Fixed: a footnote referenced more than once
- A document that referenced the same footnote in two or more places passed strict conversion and schema validation, but Word reported it as corrupt and did not open it (seen with Word 16.0.20527). The footnote's first reference stays a native footnote mark; every later one is now a footnote cross-reference field (`NOTEREF … \f \h`) that shows the same superscript number, as Word's own Insert Cross-reference > Footnote number (formatted) writes it. The number follows after F9 when a footnote is inserted earlier. This applies in paragraphs, headings, table cells, lists, quotes and callouts, and to IB `^1^` markers.
- Documents that reference each footnote once are unchanged.
- `docx-audit` reports a `NOTEREF` field whose bookmark is missing as an issue and a cached number that no longer matches as a warning.
- New QA sample `samples/qa/footnote-rereference.md`. Verification: `docs/verification-footnote-rereference-20261114.md`.

### Office letters: attachments, tables at the end and item symbols (roadmap E7)
Existing office letters change appearance where they have attachments or items nested three or more levels deep. Verification: `docs/verification-office-letter-20261114.md`.
- A letter body that ends with a full table keeps `끝.` below the table; this is now pinned by tests (no output change).
- New `letter.table_end: partial`: when the table ending the letter body is filled only partway, `이하 빈칸` goes in the first cell of the first blank row after the last written row and `끝.` is omitted (it still follows attachments). Never inferred from blank rows; an invalid value, a body that does not end with a table, or a table without a blank row after its last written row is rejected before saving. Letters without the setting are unchanged.
- **Changed appearance:** attachments follow the administrative handbook. The separate `붙임` line is gone: one attachment is one unnumbered line (`붙임  항목.  끝.`), several start on the `붙임  1.` line with later numbers aligned under `1.`, still as native Word numbering.
- **Changed appearance:** office-letter numbered items use `1.` `가.` `1)` `가)` `(1)` `(가)` `①` for levels one to seven (levels one and two are as before), with wider hanging indents for `(1)` and `(가)`. Word has no number format for `㉮`, so an eighth level is rejected in strict mode and rendered with `가` and a warning otherwise. Other profiles keep `1.` `가.` `(1)`.

### Breaking: image and logo paths are limited to allowed folders
- Images and logos that a document names by path load only from the Markdown file's folder (subfolders included) and from folders the operator adds. A path that resolves outside them (`../`, an absolute path, a UNC path, or a symlink or junction leading out) is reported as `[asset_outside_root]`: strict mode stops before saving, and non-strict mode keeps the image placeholder and a warning. Earlier versions loaded any readable local path, so a document that relied on that now needs one of the remedies below.
- Remedies: add the folder with `--asset-root FOLDER` (repeatable) or the API argument `asset_roots`, or copy the files into the Markdown file's folder and use relative paths. Text input, stream input and hand-built models have no default folder; pass `asset_roots` when they use path images.
- The location is resolved first and judged before the file is looked up, so an outside path gives the same result whether or not the file exists. A path written as absolute is allowed when it resolves inside an allowed folder.
- A house-file logo is restricted when the document's frontmatter names the house file and trusted when the operator names it (`--house`, API). Nothing in a document, house file or theme file can add a folder. Hyperlinks, Base64 images and `data:` URIs are not path-restricted.
- The plugin runner and the portable converter have no option to add folders: copy the images, the house file and its logo into the job folder. Their guidance files now say so.

### Input limits
- Five limits stop a conversion in both strict and non-strict mode and leave no output file: input size (`--max-input-bytes`, default 16 MiB), cells in one table (`--max-table-cells`, 50,000), list depth (`--max-list-depth`, 32), bytes of one image (`--max-image-bytes`, 20 MiB) and pixels of one image (`--max-image-pixels`, 50,000,000). The API takes the same values as an immutable `InputLimits`.
- Size is judged before reading or decoding: a file by its size, a stream as soon as it passes the limit, Base64 from its encoded length, pixels from the image header. Values must be positive integers; there is no unlimited value, and a document cannot raise a limit.
- In batch conversion a file over a limit fails and the other files continue.

### Rejection codes and exception types
- Exactly six codes: `asset_outside_root`, `limit_input_bytes`, `limit_table_cells`, `limit_list_depth`, `limit_image_bytes`, `limit_image_pixels`. A coded issue starts with `[code] ` and keeps the prefix inside joined messages. Existing warning sentences are unchanged.
- Strict rejections raise `StrictValidationError` (`.codes`, `.issues`) and limit failures raise `InputLimitError` (`.code`, `.limit`, `.measured`). Both are `ValueError` subclasses, so existing `except ValueError` code keeps working, and both stay reachable as the cause of wrapping errors such as `Rendering failed: ...`.
- Errors that reject a document's own settings raise `StrictValidationError` with their earlier message. Where a validator or the YAML loader raised the error, it is kept as the cause: malformed declared YAML frontmatter (including a scalar YAML cannot construct, such as the date `2026-99-01` or `!!timestamp x`), invalid frontmatter values (profile, layout, style, table specifications, terms, checks, letter settings), a metadata value of the wrong type where the cover, title block, closing or header needs text (such as `sender: {organization: 12}`; values that rendered before, including numbers, dates and lists of text, still render), and invalid content of a house or theme file named by the document. A footnote ID that is not positive and an empty input file are raised directly, without a cause. Errors in operator arguments, including a path error in an operator-named house file, keep their type.
- The plugin runner's `result.json` adds one diagnostic per coded issue (`code` is the rejection code); its other `code` values and keys are unchanged. The runner applies the input-size limit before it hashes the Markdown, so an oversized draft is rejected at stage `input`. The portable converter window explains each code in Korean.
- Control characters that XML cannot hold are diagnosed before rendering: in the Markdown body as an input warning that strict mode rejects, and in metadata or house/theme values (including YAML escapes) as a rejection. Strict rendering checks every string of the model, so a hand-built model is covered too. Non-strict rendering still replaces an affected body element with a marker; where such a character is in text outside that per-element handling (a footnote, a report-profile heading), the failure is now a `StrictValidationError` naming the character.
- A chart fence whose YAML holds a value that cannot be constructed is reported as that chart's error, like a YAML syntax error, instead of stopping the parser.
- A footnote or reference number, or a YAML integer, longer than Python converts (more than 4,300 digits) is a document rejection instead of a plain `ValueError`.
- YAML whose aliases expand to far more than the YAML holds is refused with `YAML aliases expand to too much content`: alias lists nested in alias lists, one long text repeated thousands of times, or one large mapping pulled in thousands of times with a merge key. A document of a few hundred characters to about a hundred kilobytes could keep the conversion from finishing this way. YAML that refers to itself through an alias (`loop: &x [*x]`), which used to load, is refused with `YAML structure refers to itself`. Both are decided on the parsed YAML before any value is built. In a house or theme file and in frontmatter with a declared key such as `profile:` this is a document rejection (frontmatter without one is read as simple `key: value` lines or kept as text), in a chart fence it is that chart's error, and a diagram fence stays a code block. The allowance is the larger of 100,000 and four times the length of the YAML, counting one for each value and each character of text, with an aliased value counted wherever it is used. A mapping that repeats the merge key more than 100 times is refused with `YAML mapping repeats the merge key too many times`; one merge key is all YAML needs, and its value may list several mappings. Ordinary anchors, aliases and merge keys load as before, and YAML without aliases cannot reach the allowance. Two more forms that slowed loading without any alias are refused the same way: a mapping that ends up with more than 100 integer keys of 18 or more characters, counting keys merged into it (`YAML mapping has too many very long integer keys`; quote such keys to keep them as text), and an integer written with more than 20 colons (`YAML integer has too many parts separated by ':'`). Parsing YAML still takes seconds per megabyte, so an operator who converts untrusted documents should put a time limit on the conversion.

### Korean typesetting (output changes)
- `ib-report` and `ib-memo` body text (the `IB Body` style) is left-aligned instead of justified. Korean lines break only between words, so justified Korean body text stretched word gaps to up to 4.6 times a normal space. English IB body text loses its even right edge too. The cover and disclaimer keep their alignment, and a theme with `BODY_JUSTIFY: true` still justifies the body. Page counts of the samples are unchanged.
- Every profile declares Korean (`ko-KR`) as the East Asian language in the document defaults; term-sheet already did. Word no longer breaks a line inside a Korean word after `㈜` or a closing `」` (`가나다㈜⏎는`, `「신탁법」⏎에`). Latin text keeps `en-US`, and term-sheet output is unchanged. Verification: `docs/verification-korean-typesetting-20261114.md`.
- `ib-report` and `ib-memo` turn off Word's automatic spacing between Korean and Latin text or digits, as the other five profiles already did: `2025 년`, `300 억원`, `SPC 는` now print as `2025년`, `300억원`, `SPC는`. Page counts of the samples are unchanged.

### IB table rules (opt-in, no change to existing output)
- Table specs take `total_rows` and `subtotal_rows`: lists of one-based body rows (the first row after the header rows is 1). A subtotal row gets a single rule above and bold text; a totals row also gets a double rule below. Rules use the profile's table accent colour and work in every profile. Rows are never inferred from text such as `합계`; `schedule.total` still only checks. Row numbers that are not integers, are out of range, repeat, or appear in both lists are rejected in strict and non-strict mode.
- A `type: financial` table spec can set `negative: paren`, `minus` or `triangle` to show its negative amounts as `(1,234)`, `-1,234` or `△1,234` in black. Amounts written `(…)`, `-…` or, in such a table only, `△…` in numeric columns are restyled; the digits and unit suffixes stay (a suffix goes inside parentheses: `(3.5%)`), and text, code and date columns, `▲`/`▼` and tokens such as `NM` are untouched. Without the setting nothing changes: negatives keep their written form and red (owner decision D4, 2026-11-14). Other values, or the setting without `type: financial` in the same spec, are rejected.
- Fixed after an independent review (2026-11-14): the negative style reads a cell's whole text once and restyles only a cell that is exactly one negative amount, so `-1200**.50**` no longer becomes `(1,200).50` and `1**-2**` no longer becomes `1(2)`. A unit inside the parentheses (`(3.5%)`, `(1200억원)`) and a U+2212 minus are read in every style, and `△3.5` gets a percent column's `%` like `-3.5`. Ranges, several numbers, words and negative zero keep their written form; an amount split across differently formatted text keeps it too and logs a warning that strict mode does not reject (`IBDocumentRenderer.warnings`). Alignment, column kinds and widths are judged on the written text, as without the option. The option still turns off only the automatic red; written colours and link colours stay. Tables without the option are unchanged.
- Fixed after a second independent review (2026-11-14): the negative style no longer rewrites an amount whose integer part starts with a zero (`(0001.20%)`, `−0001200` used to become `(1.20%)`, `-1,200`); it keeps the existing number formatting and shows the same text as in a table without the option, which drops leading zeros in some forms (`-0001200`, `(0001.20)%`, `-00.5`) as it always has. An amount split by a superscript or subscript piece (`-1200^.50^`) now logs the split-amount warning too. Full-width digits are read as the formatting without the option reads them, so `-１２３４` becomes `(1,234)` with `paren` instead of keeping `-1,234`. `IBDocumentRenderer.warnings` is emptied when `render` starts, so a render rejected before composition no longer shows the previous document's warnings. Without the option the automatic red still covers a colour written in the document; with it that colour shows.
- Fixed after a third independent check (2026-11-14): an amount split across differently formatted text warns even when a leading zero keeps it from being restyled (`-0001200**.50**`, `-00^.5^`). In an office letter with `letter.table_end: partial`, `이하 빈칸` on a row named in `total_rows` or `subtotal_rows` is bold like the rest of that row; letters without those lists are unchanged.
- Fixed after a fourth independent check (2026-11-14): a run holding only spaces before or after an amount (`<b>-1200</b>&nbsp;`, `**-1200** [^1]`, `<br>**-1200**`) no longer counts as splitting it, so no split-amount warning is logged and the amount is restyled while the space keeps its own text and format. A split inside the amount still warns.
- Fixed after a fifth independent check (2026-11-14): space runs and footnote markers around an amount are set apart in any order and number, not only footnote markers at the very end. `-1200**.50**[^1]<br>` now warns like `-1200**.50**[^1]`, and `**-1200** [^1]<br>` is restyled. An amount after a footnote marker is still not restyled, but a split one now warns. Tables without the option are unchanged.
- New fictional sample `samples/qa/ib-table-rules.md` shows both settings; README, AGENTS.md and the term-sheet skill reference describe them. Existing samples render pixel-identically in Word and their XML snapshots are unchanged; the model snapshots of the 11 samples with tables gain only the three new default fields. Verification: `docs/verification-ib-table-rules-20261114.md`.

### Document properties and DRAFT marking (output changes)
- Frontmatter `version` is written as the custom document property `Version` and shown after the company in the page header as a `DOCPROPERTY Version` field holding the current value (office letters show no version; the term-sheet footer's version becomes the same field with unchanged text). After editing the property in Word, F9 inside a header updates that section and Ctrl+P or print preview updates every section. An empty `version:` means no version. Verification: `docs/verification-document-properties-20261114.md`.
- `status: draft` puts a DRAFT watermark in Word's own format into every header of every section, so Design > Watermark > Remove Watermark clears every page, including the IB cover and landscape-table sections; `final` or no status adds nothing and any other value is rejected. New QA sample `samples/qa/draft-version.md`.
- File > Info now shows the document's own title, an empty author and comment, and the conversion time instead of python-docx's template values (author `python-docx`, comment `generated by python-docx`, dates of 2013). Only `docProps/core.xml` changes; page images of all samples are unchanged. A profile's stand-in title is left out, but a title the document writes is kept even when it reads `Document` or `IB Report` (term sheets reject these two titles). Outside the `term-sheet` profile a title longer than 255 characters, Word's limit for a file property, is shortened there only, with a warning; the document text keeps it whole (a term-sheet title or subtitle over 255 characters is still rejected).
- A title written as `Document` or `IB Report` is now kept as the document title, except in term sheets, which reject these two titles. With a different first H1 heading it used to be replaced by that heading in general profiles (`title: Document` with `# Chapter` gave the title `Chapter`) and, for `title: IB Report` in IB profiles, when read through `parse_markdown_file` (the CLI and converter path); and a hand-built model rendered under another profile used to take that profile's stand-in title. How a document without a written title gets its title is unchanged.

### Table and figure numbers
- A table spec `id: tbl-…` or an image file line ending in `{#fig-…}` numbers that table or figure: its caption reads `표 1. 제목` / `그림 1. 설명`, where the number is a Word `SEQ` field holding the number already worked out (tables and figures counted separately in document order) and a hidden bookmark spans `표 1`. Every profile, the term-sheet caption/unit line included. Documents without IDs are unchanged. A malformed, repeated or caption-less table `id` rejects the document; an unusable figure ID keeps the line as text and is rejected in strict mode.
- `@tbl-…` / `@fig-…` in paragraphs, lists, quotes, headings, table cells and table caption/unit/source/note text become Word cross-references (`REF _Ref_<id> \h \* CHARFORMAT`) showing the cached `표 1`; the result keeps the surrounding body formatting after Word updates it. Code, math, link destinations, `\@` and e-mail-like `a@tbl-x` stay literal. Strict mode rejects a reference to an unknown ID, a malformed reference, one inside link text, and one in the title, subtitle, an image description or a footnote; the default mode keeps such text and reports it. `docx-audit` reports a reference whose bookmark is missing as an issue and a stale reference or caption number as a warning.
- Author usage for table and figure numbers is in `README.md`, `README.ko.md` and `AGENTS.md`, including the one-time `그림` label needed to continue figure numbers with Word's Insert Caption; Word, page-image, schema and build results are in `docs/verification-captions-crossrefs-20261114.md`.
- Review fixes, behaviour change: strict mode now rejects every `@tbl-…` / `@fig-…` that the grammar reads as a reference and that does not resolve — an unknown ID, a malformed ID read whole (`@tbl-a-`, `@tbl-`, never shortened to `@tbl-a`), an ID split by formatting, and one in link text, a title, subtitle, footnote or any image description (inline images included). The `@` must follow the start of the text, whitespace or an opening bracket or quote, and `@tbl-x.example` is not a reference. One recognizer serves paragraphs, callouts, headings, the TOC preview, pipe and HTML table cells and table texts, with the same protection of code, math, escapes and link destinations. Text that does not resolve renders exactly as before (one run, as written), and the term-sheet title and subtitle write no field. A table that is not drawn gets no number (its `id` is reported, and rejected in strict mode), written caption numbers are checked against the numbers worked out, and a `{#…}` after any image that is not a numbered figure line is reported.
- `docx-audit` reads a field nested in another field's instruction and a quoted bookmark name (`REF "_Ref1"`) correctly, and judges `SEQ` numbering order only for sequences with no switch or `\* ARABIC` alone; it checks the main body only.
- Second review fixes: the parser now splits a run only around a reference that resolves (it learns the numbered IDs from a first parse) and reports every other one without touching the runs, so an unresolved reference no longer merges the pictures or term values after it, and reading an ID next to a colour span always ends. Text is read as shown, across emphasis and colour (an empty colour span adds nothing, `@tbl-a**b**.com` is a domain); a heading is judged with its `**` markers; term values are never read, in table captions and notes included. Behaviour change: strict mode also rejects a reference in a frontmatter value the document shows (the date, sender fields, cover and letter fields, term-sheet texts; the list is in `README.md`), and term-sheet date and preparer lines no longer hold a field. `docx-audit` reads a `w:fldSimple` with a field nested in it correctly.
- Third review fixes: the private-use characters U+E010 and U+E011, which the engine had used as marks for an escaped `@` and `$`, are kept as written again (they had become `@` and `$` everywhere, code included); marks are now characters the text does not hold, and none is used outside a reference scope. Behaviour change: strict mode also rejects a reference that formatting splits or that only the parsed text spells (`@**tbl-x**`, `&#64;tbl-x` in an HTML table, a YAML escape for `@`), a reference in the description of an HTML `data:` image, and, for a model built without the parser, one in an image description or footnote. A term value in a heading that becomes the document title is no longer read as a reference.
- Fourth check fixes: a reference that resolves changes nothing but its own text (P6). A table no longer formats an amount that shares a run with a resolved reference (`-001200 @tbl-a` stays `-001200 표 1`, not `-1,200 표 1`), and the IB static TOC preview keeps the heading as written (its `**`, escapes and `<br>`) with only the reference as `표 1`. The file and stream parser now fills IB metadata from the body while it parses, so a first H1 that becomes the title is judged (`# Review @tbl-missing` with `profile: ib-memo` is rejected in strict mode, as `MarkdownParser.parse` already rejected it), and a label value such as `**작성자:** {{x}}`, `\@…` or code is no longer rejected as a reference; one that resolves in its paragraph is reported where the value is shown.
- Fifth check fixes: a reference written right after other text no longer stays text without a word. `@tbl-a,@tbl-b`, `@tbl-a~@tbl-b`, `참조:@tbl-a` and `다음@tbl-a` are still not references by the grammar and render as before, but when the ID is the ID of a table or figure in the document, strict mode now rejects it with the advice to put a space before the `@` or write `\@`; an ID that names nothing, an e-mail-like `user@tbl-x` and a doubled `@@` are untouched. A prefix with capitals (`@Tbl-a`, `@FIG-a`) is reported as a malformed reference instead of being ignored. Strict mode also rejects a reference in `letter.appendix_label` and in the cover's `report_type`, which were shown but not checked.
- With E8's version in the page header, strict mode also rejects a reference in `version` wherever the header shows it (not in an office letter, whose header has no version; the term-sheet footer was checked already).
- The reference grammar, the rejected inputs and the audit scope are described in `README.md`, `README.ko.md` and `AGENTS.md`; the two independent reviews' findings (twelve and nine), their fixes and the re-run checks are recorded in `docs/verification-captions-crossrefs-20261114.md`.

### Fixes
- `w:updateFields` is inserted at its schema position in `settings.xml` in every profile. Output changes only in element order.
- Logo paths written with percent-encoding are resolved and judged candidate by candidate, like body images. A relative logo path is made absolute without following links, so a Windows drive-relative path (`Z:logo.png`) keeps working.
- A line that starts with `+ ` is a bullet item, like `- ` and `* `. Such a line also ends the paragraph before it.
- `#####` and `######` headings are headings, rendered with the level 4 style; they used to be paragraphs that kept their hash marks. A references header at those levels (`##### References`) starts the reference section like one at levels 1 to 4, so its items appear once, as endnotes.
- A backslash escapes every ASCII punctuation character, as in CommonMark. The fourteen that kept their backslash (`! # % & + , / : ; < = > ? @`) now lose it in paragraphs, headings, lists, quotes, callouts, emphasis, link text and table cells. Unchanged: code spans and blocks, link destinations, an escaped `<br>`, footnote text, and everything between dollar signs (`$5\%$`, `$a\,b$`), whether or not that context renders math. The engine cannot tell currency from math there, so an escape between two currency dollar signs on one line also keeps its backslash. In quotes and numbered headings the link-destination rule covers destinations without spaces or parentheses. With table spans off, an escaped `<<` shows as `<<`, as an escaped `^^` already showed as `^^`.
- In a table cell an escaped backslash is resolved once. `x\\*` shows `x\*`; it used to be unescaped twice and show `x*`. Paths written with doubled backslashes (`C:\\Users`) show as before.
- A closed code fence keeps its text exactly: blank lines and spaces at its end are no longer dropped, and a blank line no longer carries a one-space run. Line heights in Word are unchanged.
- Headings keep the characters of code spans and escaped punctuation (`` # `**kwargs` `` and `# \*literal\*` used to lose their asterisks). Other headings render as before.
- A whitespace-only line in a fenced code block keeps its own whitespace.
- `docx-audit` reads the package's content-type list first and checks every part it declares as XML, and every relationship part, with entity resolution, DTD loading and network access off, before opening the document. Part extensions are read by python-docx's own rule, so a part without an extension is covered. A package whose content-type list is missing or unreadable is reported and not opened. A package with a part that declares a DTD or entities is reported as an issue naming the part and is not opened or expanded. Results for ordinary documents are unchanged.

### Verification infrastructure
- CI gate `word-schema`: every sample (18 Markdown samples, 20 documents with the charts-on and classic-chart variants) is rendered in strict mode and checked with OOXML-Validator v2.1.6, downloaded and verified against a pinned SHA-256. The validation script verifies the downloaded archive in the same run that executes it, so an unverified validator never runs. An error not covered by `scripts/word_schema_exceptions.json` (currently empty) fails the job, and an exception covers an error only when the error type and description also match its evidence. See `scripts/word_schema_validation.md`.
- Snapshot tests pin the parsed model and every XML part of every sample; property tests (Hypothesis, fixed examples) check visible text, table cells, literal code and escapes, and that strict conversion either saves or rejects. The gaps they found in Markdown reading are fixed (see Fixes); the one strict `xfail` left in `tests/test_markdown_properties.py` records the intended tree-value emphasis inside code blocks. `tests/test_config_properties.py` applies the save-or-reject property to generated house and theme file content and to YAML built with aliases, and checks that each conversion finishes.
- CI also runs `ruff format --check`. `syrupy` and `hypothesis` are development-only dependencies.
- New engine module `input_safety.py`.

### Repository upkeep
- Removed two sample files with real company names and the prototype script that read them; test names were replaced with fictional ones. Earlier commits are not rewritten.
- Applied `ruff format` to the whole tree (the commit is listed in `.git-blame-ignore-revs`) and modernized type annotations. Sample output was compared before and after: all XML parts identical.

### Documentation
- The roadmap's status section records the goals and order agreed on 2026-11-14 (`docs/improvement-roadmap-20260929.md`).
- The office-letter rules (item symbols, `붙임`, `끝.`) were compared with the current text of the regulation and its enforcement rule at law.go.kr on 2026-11-14; they match (`docs/verification-office-letter-20261114.md`, section 1.1). No output change.

### Internal structure
- `ib_renderer.py` and `md_parser.py` are split into twelve internal files (`ib_render_*.py`, `md_parse_*.py`) by moving code only; every name is still imported from `ib_renderer` and `md_parser`, and output, commands, messages and log names are unchanged. Verification: `docs/verification-large-file-split-20261113.md`.

## [2.0.0-beta.1] - 2026-10-08

First public distribution prerelease. The release tag identifies this delivery set; engine/package metadata remains **2.0.0 (Beta)** and the separately versioned plugin remains **0.1.0**.

- Ship the same Markdown-to-Word engine as a Windows portable converter, a Claude Code / Codex source plugin, and an advanced Codex source-project kit.
- Put workflow selection first in both READMEs; distinguish distribution archive names and engine/plugin versions.
- Include synthetic examples and per-file manifests. The Windows package includes Python and dependency notices; source/plugin archives do not bundle a runtime.
- Keep the engine features listed below, including seven profiles, term variables, numerical checks, house styling and opt-in cleanup of externally converted Markdown.
- This is a prerelease, not financial/legal approval or a guarantee of page layout. Claude web/Cowork, native host GUI installation and a separate Python-uninstalled Windows machine are not certified. The release notes record the exact tested artifacts, environments and limitations.

## Engine source changes included in 2.0.0-beta.1 - 2026-09-29

### Converted term-sheet input (found on a second real term sheet)
- `md-format --converted-term-sheet` cleans Markdown from external HWP/Word converters into term-sheet input: bold numbered lines, or numbered lines followed by a table, become `##` chapter headings; one-row band tables become headings; cover lines before the first chapter move to frontmatter (`confidential_label`, `title`, `subtitle`, `date`, `disclaimer`) and cover images are removed for the house `style.logo`.
- Every moved, rewritten, removed or kept line is reported with its input line number (a range for multi-line changes), including one-line numbered paragraphs left as text. Unclear cover lines stay in place, existing frontmatter lines and keys (case-insensitive) are kept, `prepared_by` is never inferred, and only top-level blocks change: indented code, list and quote blocks, fences and HTML tables (nested ones included; a one-row band becomes a heading only when its text has no inline syntax characters and an HTML band has nothing outside its cells) stay as written. A YAML `...` closer becomes `---` and flow-style frontmatter is rewritten as block YAML, both reported. The parser's default path and the formatter's default output are unchanged.
- New engine module `converted_md_cleaner.py`.

### Term-sheet house style (found on a second real term sheet)
- House (and frontmatter) `style` options: a cover page (`cover: page`) with an optional logo (path or `data:` URI), a boxed disclaimer, header and footer accent rules, the confidentiality label colour, the footer page format (`- {page} -`) and position, a dark table header and open-sided tables. Frontmatter settings override the house file key by key; the defaults keep the standard layout unchanged.
- A null `style` value is a setting error (omit the key for the default), so it no longer passes validation and then stops the footer or drops the logo. `page_number` rejects every line break, including carriage returns. `label_color: ""` keeps the default grey, and frontmatter `logo: ""` removes a house logo.
- A landscape table that directly follows a lone page break (cover page, TOC) drops that page break, because its section break already starts a new page. Word 16 rendered the same pages before and after; the redundant break could show as a blank page in other viewers. A paragraph with several page breaks is kept.

### Numeric checks (found on a second real term sheet)
- `checks:` declares relations between term values (`all_in = issue_rate + credit_fee + running_cost`, `facility = amount * 1.05`). Values are read as displayed: Korean money units, `%`/`%p`, bp, `개월`/`년` and plain numbers. The default tolerance is half of the left value's display step, and failures are warnings that strict mode rejects.
- The checks and their generated values are stored in the DOCX (`ibrep.checks`), and `docx-audit` re-evaluates them with the current tagged values (`terms.failed_checks`).
- Table spec `schedule` checks a repayment schedule's arithmetic: balance steps, final zero, repayments equal to the principal (a number, or a money term converted with the table `unit`), the totals row and an optional stated weighted average life.
- New engine module `numeric_checks.py`. The term-sheet sample declares its checks and its schedule.

### Table structure (found on a second real term sheet)
- Table spec `header_rows` draws several header rows in every profile: shaded, merged where spans say so, and repeated on every page. HTML tables keep the rows their header spans cover as header rows instead of joining them into one. `base_case` rows count from the first body row, and zebra shading starts on the first body row.
- Term sheets: a cell that starts in the second label column and spans into the content columns is laid out as content; a first-column label stays a label however far it spans.
- Term-sheet grid tables size each column to fit its lines and share the spare width equally, so short amount columns are no longer starved while date and label columns balloon. Tables whose content cannot fit side by side keep the content estimate.
- Column kinds skip dash placeholders (`-`, `–`), so an amount column that starts with them is still numeric and right-aligned.

### Input loss in converted documents (found on a converted real term sheet)
- `*` and `_` emphasis needs flanking delimiters (CommonMark): an opening delimiter followed by whitespace, or a closing one preceded by it, stays literal. `2 * 3 * 4` and spaced note markers (`매출처* ...`, `* 주요 매출처`) keep their asterisks instead of losing them to a false italic; `** text **` is no longer bold.
- HTML `<table>` blocks, as HWP/Word converters write them, become Word tables in every profile: `colspan`/`rowspan` merge cells (empty rows under a span keep their place), block tags (`<p>`, `<div>`, `<li>`, nested rows and tables) and `<br>` break cell lines, `<b>`/`<strong>`, `<i>`/`<em>`, `<code>`, `<sup>`/`<sub>`, colour spans and `<a href>` format text and combine when nested, `<img>` becomes a cell image (`data:` URIs included), `{{key}}` references are substituted, and a nested table is flattened into its cell. Cells are built directly as runs, so HTML text (including decoded `&lt;tags&gt;` and Markdown characters) is never re-read as Markdown. Several header rows merge into one header row. Text outside cells, extra tables on a closing line and unclosed tables are reported, and strict mode rejects them.
- Images inside text and table cells (`![alt](path)`) are inserted inline and fitted to the cell width; a failed image leaves a visible marker that strict mode rejects. An image is one unit: `$` in its path is not math, surrounding emphasis still applies, its fields are never term-substituted, and image-like text inside a link destination stays part of the link. A standalone `<img>` line is an image.
- Image paths written percent-encoded (`images/a%20b.png`) find their file; a name that really contains `%` is still tried first.

### Internal memo rendering (found on a real memo)
- Inline code is rendered without its backticks in the code font (`CODE_FONT`); its text, including edge spaces in term-sheet lines, stays literal and outside table number formatting. Plain-profile callouts render inline code and links like body text.
- Local file links (angle-bracket destinations, drive or `./`/`../` paths, document extensions) become Word hyperlinks. Saving through the CLI, converter or registry rebases links on the DOCX folder: relative links keep reaching their file, absolute paths inside the DOCX folder become relative, and other absolute paths stay `file:///` links with a log warning. `#` and `%` in absolute paths are literal; a `#` after a document extension in a relative link is a fragment, and `file:` fragments such as `#page=2` are kept. UNC paths become `file://server/share` links; targets that are not valid local paths are kept as written with a warning. Reference definitions with spaces, brackets or any path form resolve correctly.
- General profiles turn off Word's automatic Korean/Latin and Korean/number spacing (`SPC는`, `제2종`, `300억원`), as the term-sheet profile already did.

### Existing-output fixes (schema order, forced TOC, audit encoding)
- Insert table borders, cell fills and margins, paragraph borders and run styles in ECMA-376 schema order in every profile (`ooxml_order.insert_ordered`). Output changes only in element order; content is identical.
- `business-report`, `meeting-minutes`, `office-letter` and `ib-memo` without a cover now render their title opening before a forced TOC, and the TOC preview no longer lists the title heading (matching `ib-report` and `term-sheet`).
- `docx-audit` writes its JSON report as UTF-8 regardless of the console code page, so redirected output parses on Windows (cp949).

### Term-sheet profile, explicit cell spans and house boilerplate
- Add the seventh profile, `term-sheet`, with validated house/frontmatter text, source-relative house paths and a `--house` override. Real deal documents and institution wording stay outside the repository.
- Resolve explicit `^^`/`<<` cell spans and label columns; support escaped literal markers, rectangular merge validation and per-table opt-in for other profiles.
- Render term-sheet documents: opening block (title, subtitle, date, prepared-by, disclaimer), confidentiality header and version/page footer on every section, labelled term tables with fixed label widths, label tiers, merged cells, per-line hanging indents and estimated row splitting, a two-row confirmation box, and Korean word-boundary wrapping without automatic Latin/number spacing.
- Merge validated spans in every profile's tables; add the optional table `note` (below the table, right-aligned) for every profile.
- Add a fictional Korean ABCP sample, repayment schedule and freshly written house boilerplate, plus bilingual authoring documentation.

### Term variables and consistency checks
- Add `terms:` values referenced as `{{key}}` in every profile, substituted at parse time as literal runs (never re-parsed, excluded from number formatting). Undefined keys warn and fail strict mode.
- Wrap substituted values in Word content controls tagged `ibrep:term:<key>` and snapshot the generated values in `ibrep.term.<key>` custom properties; `--no-term-tags` / `layout.term_tags: false` emits plain text.
- `docx-audit` reports `mismatched`, `changed`, `missing` and `indicative` term values after Word edits as warnings; documents without terms keep the previous JSON output.

### Title block without a cover (owner decision, 2026-09-29)
- When the cover is not rendered (`--no-cover`, `termsheet`/`legal-memo` presets), `ib-report` now starts with a title block (title, subtitle, date/author) before the TOC instead of omitting the title. The block is not a TOC entry; a matching H1 or inferred subtitle appears once. Cover-on output is unchanged.

### Korean glyphs in chart, equation and diagram images
- Rasterized images now use an installed CJK-capable font (preferred theme font first, then Malgun Gothic, Apple SD Gothic Neo, Nanum, Noto/Source Han Sans KR). Previously Linux fell back to DejaVu Sans and dropped every Hangul glyph. DOCX font declarations are unchanged.
- If Hangul must be rasterized and no CJK font is installed, strict mode rejects before saving; non-strict mode warns. Linux CI installs `fonts-nanum`.

### Python 3.12 floor (owner decision D1, 2026-09-29)
- Require Python 3.12+ (`requires-python >=3.12`); CI tests Ubuntu/Windows on Python 3.12 and 3.13, and the syntax gate checks 3.12. The lock file only drops old-Python resolution forks; dependency versions are unchanged.
- Python 3.8–3.11 are no longer supported; use an earlier source revision for those runtimes.

### Themes, section presets and opt-in charts
- Port PR #5 chart fences as proper model elements through the shared renderer: grouped bar, line and cumulative waterfall, retained YAML syntax plus `type`, `unit` and unscaled number formats. Charts default off; CLI/API options override frontmatter.
- Render charts to in-memory PNGs with Figure/Agg and per-artist Korean fonts/colors, without pyplot or rcParams mutation. Strict failures reject before saving; non-strict failures retain the source code panel and a named diagnostic.
- Add immutable `ib-report`, `termsheet`, `legal-memo` and `lecture-note` section bundles, `--preset` / `--list-presets`, and frontmatter `preset`. Explicit fields override caller presets, then YAML fields/presets, then profile defaults.
- Extend request-local themes with typed uppercase presentation fields, stricter color/size validation, paired RGB/hex handling, and themed code-panel backgrounds. Preserve the default/mono output and general-profile semantics.
- Package the chart engine explicitly and add a fictional Korean chart sample, usage documentation and parse/render/CLI regressions. No retired Word-to-Markdown code or global-style loader is restored.

### Input-loss and correctness hardening (2026-09-29)
- Stop silent content loss: escaped dollars (`\$5`), escaped emphasis, prose/tables after a `References` list, unrecognized leading `**Label:** value` paragraphs, dash-only table body rows, list continuation lines, and CRLF list items.
- Numeric table cells keep native footnote references and are no longer re-formatted from concatenated run text (`1234[^1]` stays `1,234` plus the footnote).
- Equation rendering failures are renderer errors: strict mode rejects them before saving; non-strict keeps visible fallback text.
- Shared fence scanner (backtick/tilde, 4+ fences, paragraph interruption); setext `===` H1; HTML comments are not printed; reference-style links resolve to hyperlinks; image titles and `<angle-bracket>` destinations parse correctly; literal `[^n]` inside code is not a footnote.
- Consecutive leading metadata lines (`**Date:**`/`**Analyst:**`) populate separate fields. Recognized header labels are canonicalized (`date`, `analysis_period`, `analysis_basis`). An inferred IB subtitle stays on the cover and becomes a body heading when the cover is disabled.
- Nested ordered lists restart under each parent item; start overrides target the actual level.

### Robustness and performance (2026-09-29)
- Atomic saves through a sibling temp file and replace (existing reports survive failed writes; file mode preserved); exclusive, collision-resistant locked-file fallback names.
- Batch mode rejects colliding output names before writing and exits non-zero when any input fails. Missing qualified input paths no longer fall back to an unrelated same-named file.
- Thread-safe default converter registry initialization. Diagram/equation rendering no longer mutates global Matplotlib state and releases figures/temp files on failure.
- Render-path structural validation no longer resolves styles per paragraph: a 2,000-element document renders about 60% faster. `docx-audit` validates numbering references and reports placeholder-like user text as warnings.
- GitHub Actions workflow (Ubuntu/Windows): ruff, mypy, pytest, build, exact wheel payload, Python 3.8 syntax gate.

### Office-letter production quality
- Render inline HTML breaks in paragraphs, emphasis, headings, lists and tables while preserving escaped/code literals and link destinations.
- Compose formal letter metadata, native attachment numbering, closing/signatory/issue/contact details, and a validated explicit `letter.appendix_heading` boundary through the shared renderer.
- Align wrapped metadata values and suppress the redundant company page header. Keep meaningful heading pagination controls; do not blanket-enable them on body text.
- Separate structural errors, pagination-marker warnings and visual-review status in `docx-audit`.
- Harden Windows Word QA: reject stale output directories, validate expected page counts, record file hashes and Word version, and leave visual review pending until pages are inspected.
- Add synthetic regressions and a complete appendix-letter example. Private transaction files are not fixtures. Word→Markdown remains retired.

## [2.0.0] - 2026-09-14

### Breaking changes
- Retired in-house Word→Markdown development by product decision. Removed the inverse CLI, parser, Markdown renderer, OMML reverse converter, roundtrip audit, and their dedicated tests. Recovery point: `d819bbb` / `codex/archive-word-to-md-d819bbb`.
- The built-in registry now supports only Markdown input and DOCX output. `docx-audit` replaces roundtrip checks with structural checks, not semantic reverse conversion.
- Sensitivity base-case highlighting now requires explicit coordinates; the engine no longer guesses the centre cell.

### Added
- Six document profiles: `ib-report`, `ib-memo`, `plain`, `office-letter`, `business-report`, `meeting-minutes`.
- Validated YAML metadata, layout settings, small YAML themes, CLI overrides, and strict diagnostics.
- A4 office layouts, recipients/sender/attachments, report and meeting metadata, native Korean multilevel numbering.
- Explicit table column roles, captions, units, sources, as-of dates, landscape sections, repeating headers, and native external hyperlinks/numeric footnotes.
- Shared model module, isolated request-local styles, examples, structural audit and profile regression tests.
- Repeatable Windows Word page-image QA script and long-table/landscape fixtures.

### Fixed
- Empty cells and escaped pipes keep their original columns; all-empty rows are retained.
- Financial number formatting reaches the actual output runs, including bold numbers and negative colouring.
- CLI, API and registry use one composition path with consistent headers, page fields and disclaimer toggles.
- General documents retain their References sections and do not use IB financial/header inference.
- Distribution packages explicitly include engine modules and exclude private reports and retired modules.
- Valid UTF-8 Korean is decoded before statistical detection; legacy EUC-KR/CP949 remains supported. Local images resolve relative to the Markdown file.
- Declared malformed YAML fails clearly; long YAML titles and explicit profile overrides retain the intended profile.
- Explicit footnotes work in headings and table headers; plain superscripts are not mistaken for footnotes.
- TOC preview entries are inside the field result and are replaced on update, without duplicate entries or the TOC listing itself.
- Neutral office titles no longer inherit the default Word title border; explicit fonts win over theme fonts. IB memo spacing and section-aware header alignment are refined.

## [1.0.3] - 2026-04-13

### Fixed
- Improved unicode LaTeX fallback rendering so mixed Korean equations preserve readable Greek letters and math operators instead of emitting raw LaTeX commands.
- Added regression coverage for Korean math fallback cases such as `\alpha` and `\sum`.

## [1.0.2] - 2026-04-13

### Changed
- Installed `matplotlib` through the default dependency set so Markdown LaTeX renders during standard Markdown-to-Word conversion.
- Added a readable plain-text image fallback for LaTeX expressions that include Korean text or other non-ASCII content.
- Normalized CLI stdout and stderr to UTF-8 on Windows so logging and piped output stay stable with report titles and Unicode text.

### Fixed
- Removed standalone HTML anchor tags such as `<a id="제3장"></a>` before Markdown paragraphs are rendered into Word.
- Preserved smoke-test report generation on Windows even when console encoding cannot represent some characters directly.

### Documentation
- Updated installation guidance to reflect that LaTeX rendering is part of the default install path.

## [1.0.1] - 2026-03-24

### Changed
- Improved Markdown-to-Word table rendering so body columns use content-aware widths instead of near-uniform spacing.
- Inferred table body alignment from the first 2-3 data rows so textual columns stay left-aligned while numeric columns align right.
- Switched cover page and table-of-contents typography to `Malgun Gothic`, including Word-generated `TOC 1` to `TOC 4` styles.

### Fixed
- Reduced unnecessary line wrapping in narrow numeric columns and long descriptive table columns.
- Prevented mixed digit-text codes such as `A-101` from being misclassified as numeric body columns.

### Documentation
- Synced project progress notes in `next_step.md` and `roadmap.md` with the current `main` implementation state.
