"""Genre-neutral prose points listed in the agent runner's result (hangeul-gosu review H5).

`prose_style` lists a short, closed set of wording points that hold for any
Korean business document: a double passive, `~에 있어서`, `~을 필요로 하다`, a
dash (not the one after a paragraph's label) or an exclamation mark in a
sentence, an emoji, `단순한 A가 아니라 B`,
and one table with a column that mixes sentence endings (`~한다.` and `~함`). Rules that
come from one genre's word counts (owner decision HD5, 2026-12-09) and the
`천원 → 천 원` rule, which contradicts the amount units of financial
documents, are not here.

Like the content checks, the list is advice: it never changes `ok`, the
status or the document, and only the runner's result holds it (HD3). Each
entry is a place for an author to judge, not an error. The rules are written
anew; no hangeul-gosu code is copied.

Text that is not the author's to rewrite is not read: code, quoted text (in
`“”`, `""`, `「」`, `『』`) and every paragraph of the texts the caller names
(locked wording, house text).
"""

import re
from collections.abc import Iterable
from typing import Any

from docx.document import Document as DocxDocument
from docx.oxml.ns import qn

from content_checks import _OBJECT, _context, _squeezed, _wording_paragraphs

# ═══════════════════════════════════════════════════════════════════════════════
# RULES
# ═══════════════════════════════════════════════════════════════════════════════

# (rule, pattern, reason). Each pattern is a run of literals and short classes:
# linear in the paragraph.
_RULES: tuple[tuple[str, re.Pattern[str], str], ...] = (
    (
        "double_passive",
        re.compile(
            r"(?:되어|보여|쓰여|불리워|나뉘어|읽혀|잊혀|믿겨|담겨|짜여|열려|닫혀|모여|바뀌어|놓여)"
            r"(?:지|진|져|졌|질)"
        ),
        "a double passive; write the plain passive (`되어진다` → `된다`, `보여진다` → `보인다`)",
    ),
    (
        "translated_phrase",
        re.compile(r"에게?\s?있어서(?:는|도|의)?"),
        "`~에 있어서` reads as a translation; write `~에서`, `~에` or `~할 때`",
    ),
    (
        "translated_phrase",
        re.compile(r"[을를]\s?필요로\s?(?:하|한|할|함|합|했|해)"),
        "`~을 필요로 하다` reads as a translation; write `~이 필요하다`",
    ),
    (
        "dash",
        re.compile(r"(?<=[^\s\d—―￼])\s*[—―]+\s*(?=[^\s\d—―￼])"),
        "a dash inside a sentence; write a comma, a colon or two sentences",
    ),
    (
        "exclamation",
        re.compile(r"(?<=[가-힣A-Za-z0-9)\]])[!！]+(?![=\w])"),
        "an exclamation mark in a business document; end the sentence with a period",
    ),
    (
        "emoji",
        re.compile("[\U0001f000-\U0001faff]+"),
        "an emoji; a reader's fonts may not have it",
    ),
    (
        "contrast_frame",
        re.compile(r"단순(?:한|히)\s[^.!?￼]{1,40}?(?:이|가)?\s?아니라"),
        "`단순한 A가 아니라 B`; say what it is without the contrast",
    ),
)

_QUOTED_RE = re.compile(r"“[^“”]*”|\"[^\"]*\"|「[^「」]*」|『[^『』]*』")
# A table cell of at least this many characters counts for mixed endings.
_ENDING_MIN_CHARS = 10
_SENTENCE_END_RE = re.compile(
    r"(?:한다|된다|이다|있다|없다|는다|았다|었다|였다|니다|린다|진다)\.?$"
)
_NOMINAL_END_RE = re.compile(r"[함임음됨]\.?$")
_ENDING_MIN_CELLS = 3
_EXCLUDED_MIN_CHARS = 8
# A dash this near the start of a paragraph follows a label, not a clause.
_LABEL_MAX_CHARS = 24
_SENTENCE_LAST = ("다", "요", ".")


def prose_style(doc: DocxDocument, excluded: Iterable[str] = ()) -> list[dict[str, Any]]:
    """List the genre-neutral prose points of a document (review H5).

    Shown text is read as the other wording checks read it
    (`content_checks._wording_paragraphs`: code aside, runs of whitespace as
    one space). Quoted text is not read, nor a paragraph that one of the
    `excluded` texts holds whole, whitespace aside (a line of locked wording
    or of house text; texts of fewer than 8 characters exclude nothing).

    Args:
        doc: Open document to read without modifying it.
        excluded: Texts that are not the author's to rewrite. Each line of
            each text is one such text.

    Returns:
        One entry per place, in reading order (a dash within 24 characters
        of a paragraph's start follows a label and is not listed, unless a
        sentence ends before it): `rule`, `text` (what was
        found), `part`, `heading`, `context` and `reason`. After them, one
        `mixed_endings` entry per table with a column whose cells end both
        as sentences (`~한다.`) and as nominal phrases (`~함`): `part`,
        `heading`, `columns` (the one-based columns that mix), the counts
        `sentences` and `nominal` of those columns' cells, one example of
        each from the first such column and `reason`. Each column is judged
        on its own, so a column of labels beside a column of sentences is
        not listed. A cell merged across columns belongs to none and is not
        counted; a cell merged down counts once.
    """
    kept = "\n".join(
        squeezed
        for text in excluded
        for line in text.splitlines()
        if len(squeezed := _squeezed(line)) >= _EXCLUDED_MIN_CHARS
    )
    found: list[dict[str, Any]] = []
    tables: dict[Any, dict[str, Any]] = {}
    rows: dict[Any, dict[Any, int | None]] = {}
    for label, heading, text, paragraph, quotable in _wording_paragraphs(doc):
        if kept and _squeezed(text.replace(_OBJECT, "")) in kept:
            continue
        masked = _unquoted(text)
        for rule, pattern, reason in _RULES:
            for match in pattern.finditer(masked):
                if rule == "dash" and match.start() <= _LABEL_MAX_CHARS:
                    # `① 집금 단계 — 매출처 지급금은 …`: a label and its text,
                    # unless what stands before the dash ends as a sentence.
                    if not masked[: match.start()].rstrip().endswith(_SENTENCE_LAST):
                        continue
                found.append(
                    {
                        "rule": rule,
                        "text": match.group().strip(),
                        "part": label,
                        "heading": heading,
                        "context": _context(quotable, match.start(), match.end()),
                        "reason": reason,
                    }
                )
        table = next(paragraph.iterancestors(qn("w:tbl")), None) if label == "body" else None
        if table is not None:
            cell = masked.replace(_OBJECT, "").strip()
            if len(cell) >= _ENDING_MIN_CHARS:
                kind = (
                    "sentences"
                    if _SENTENCE_END_RE.search(cell)
                    else ("nominal" if _NOMINAL_END_RE.search(cell) else None)
                )
                column = _grid_column(paragraph, rows) if kind is not None else None
                if kind is not None and column is not None:
                    entry = tables.setdefault(table, {"heading": heading, "columns": {}})
                    endings = entry["columns"].setdefault(column, {"sentences": [], "nominal": []})
                    # Counted as shown; the example a table gives is quoted.
                    endings[kind].append(
                        cell
                        if quotable is text
                        else _unquoted(quotable).replace(_OBJECT, "").strip()
                    )
    for entry in tables.values():
        mixing = [
            (column, endings)
            for column, endings in sorted(entry["columns"].items())
            if endings["sentences"]
            and endings["nominal"]
            and len(endings["sentences"]) + len(endings["nominal"]) >= _ENDING_MIN_CELLS
        ]
        if mixing:
            first = mixing[0][1]
            found.append(
                {
                    "rule": "mixed_endings",
                    "part": "body",
                    "heading": entry["heading"],
                    "columns": [column + 1 for column, _ in mixing],
                    "sentences": sum(len(endings["sentences"]) for _, endings in mixing),
                    "nominal": sum(len(endings["nominal"]) for _, endings in mixing),
                    "examples": [first["sentences"][0], first["nominal"][0]],
                    "reason": "a table column ends its cells both as sentences and as nominal "
                    "phrases; use one ending in the column",
                }
            )
    return found


def _unquoted(text: str) -> str:
    """A text whose quotations are object marks, one for each character."""
    return _QUOTED_RE.sub(lambda quotation: _OBJECT * len(quotation.group()), text)


def _grid_column(paragraph: Any, rows: dict[Any, dict[Any, int | None]]) -> int | None:
    """The zero-based grid column of a table paragraph's cell.

    Args:
        paragraph: A paragraph element inside a table.
        rows: Columns already worked out, by row; each row is read once.

    Returns:
        The column, or None for a cell merged across several columns, which
        belongs to no one column.
    """
    cell = next(paragraph.iterancestors(qn("w:tc")), None)
    row = cell.getparent() if cell is not None else None
    if row is None:
        return None
    if row not in rows:
        columns: dict[Any, int | None] = {}
        at = 0
        for sibling in row.iterchildren(qn("w:tc")):
            span = sibling.find(f"{qn('w:tcPr')}/{qn('w:gridSpan')}")
            width = int(span.get(qn("w:val"), "1")) if span is not None else 1
            columns[sibling] = at if width == 1 else None
            at += width
        rows[row] = columns
    return rows[row].get(cell)
