"""Content checks listed in the agent runner's result (hangeul-gosu review).

They read a saved DOCX as Word shows it and list what an author should look
at again. They never change `ok`, the status or the document, and the
`docx-audit` report does not include them (owner decision HD3, 2026-12-09:
the runner's result only). `docx_audit` stays a structural audit.

Changelog (unresolved markers, hangeul-gosu review H1):
    - `unresolved_markers` lists every `[확인 필요: …]`, `[… 확인]` and `○○`
      a reader sees (moved here from `docx_audit`). A footnote referenced
      again (a `NOTEREF` result) now reads as a note mark (U+FFFC), like its
      first reference, so its number is no longer in `marker` or `context`.
    - All three checks read decomposed Hangul (conjoining jamo) composed, as
      Word draws it; a marker in full-width brackets counts, and a bracket
      is read only when it closes (linear time).
    - Header and footer markers already listed are kept in a set: a header
      of many different markers took quadratic time.

Changelog (office-letter notation and defined names, hangeul-gosu review H3, H4):
    - `office_notation` lists dates, times, amounts and attachment lines of an
      office letter that differ from the notation of the 「행정업무운영 편람」.
      The rules are written anew from the public 편람; no hangeul-gosu code is
      copied.
    - `abbreviation_reuse` lists a long name written again in a sentence after
      `(이하 “X”)` defined a short name for it.
    - Both read the shown text without footnote marks (a note's later
      references, `NOTEREF` results, too), pictures and the characters Word
      shows as nothing (zero-width spaces and joiners, direction marks), fold
      digits and full-width marks to ASCII, and run in time linear
      in the text: a run's properties are read once, possessive runs, each
      definition reads only the text after the previous one, and reuses are
      found through one tree of the names' characters, no name longer than 60
      characters.

Changelog (changes between two renders and locked wording, hangeul-gosu review H6):
    - `text_changes` lists where the shown text of two documents differs:
      changed, added and removed paragraphs, by part. Formatting is not
      compared. Paragraphs are matched on those that occur once in both
      documents (no `difflib`, whose matching is quadratic).
    - `locked_text` lists the paragraphs of a locked-wording text that the
      document does not show, whitespace aside.

Changelog (declared term groups and required items, hangeul-gosu review H12, H13):
    - `term_variants` lists each declared group of expressions for one thing
      of which the document shows two or more (`대출약정` and `대출 약정`).
    - `required_items` lists each declared item none of whose expressions the
      document shows. Both read only what a checks file declares; nothing is
      inferred from the text.

Changelog (fonts, hangeul-gosu review H15):
    - `fonts_used` lists the fonts a document names, with the number of runs
      and of style or numbering definitions that name each. A reader's
      computer replaces a font it does not have.

Changelog (identifier shapes, hangeul-gosu review H11, owner decision HD7):
    - `identifier_shapes` lists the resident and foreigner registration
      numbers a document shows, told from other numbers by their date, their
      seventh digit and their check digit, with the number masked. A
      corporate registration number is not listed.
    - `mask_identifiers` masks those numbers wherever another list of the
      runner's result quotes the document (2026-12-10).
    - A finding's context is cut from the paragraph with those numbers
      already masked, so a cut inside a number shows no digit (2026-12-20).
"""

import bisect
import functools
import itertools
import re
import unicodedata
from collections import Counter
from collections.abc import Iterator, Sequence
from typing import Any

from docx.document import Document as DocxDocument
from docx.opc.constants import CONTENT_TYPE as CT
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from docx_audit import (
    _REMOVED_CONTENT,
    _RUN_CONTENT_TAG_SET,
    _W,
    _parse_xml_part,
    _run_content_text,
    _StyleLookup,
    _unread_branch,
    _visible,
)
from render_styles import IBStyle

# ═══════════════════════════════════════════════════════════════════════════════
# SHOWN TEXT
# ═══════════════════════════════════════════════════════════════════════════════

# The renderer's hidden bookmark in the first paragraph of every code panel
# (`IBDocumentRenderer._SEMANTIC_BOOKMARK_PREFIX` + `ElementType.CODE_BLOCK`).
_CODE_BLOCK_BOOKMARK_PREFIX = "_ibrep_CODE_BLOCK_"
# Characters of text shown on each side of a finding in its context.
_CONTEXT_CHARS = 30
_OFF_VALUES = frozenset({"0", "false", "off"})
_OBJECT = "￼"
# Characters Word shows as nothing (zero-width space, joiners, word joiner,
# byte order mark, direction marks): H3 and H4 read the text without them.
_ZERO_WIDTH = frozenset(
    "\u200b\u200c\u200d\u2060\ufeff\u200e\u200f\u061c\u180e"
    "\u202a\u202b\u202c\u202d\u202e\u2061\u2062\u2063\u2064\u2066\u2067\u2068\u2069"
)

# Conjoining Hangul jamo, with the syllable before them that a final
# consonant joins (`가` + `ᆨ` is `각`).
_JAMO_RE = re.compile("[가-힣]?[\u1100-\u11ff\ua960-\ua97f\ud7b0-\ud7ff]+")

Finding = dict[str, str | None]


def _code_font(doc: DocxDocument) -> str | None:
    """The font that marks inline code, or None when code looks like text.

    Inline code is a run in the font of the first code panel, else the default
    `CODE_FONT` (a theme can change it). Where a style of the document uses
    that font, code does not look different from text and every run is read.
    """
    code_font: str | None = _code_panel_font(doc.element.body) or IBStyle.CODE_FONT
    if any(
        fonts.get(qn("w:ascii")) == code_font for fonts in doc.styles.element.iter(qn("w:rFonts"))
    ):
        return None
    return code_font


def _body_paragraphs(
    doc: DocxDocument, code_font: str | None, read_panels: bool = False
) -> list[tuple[str, list[bool], str | None]]:
    """Each main-body paragraph's shown text, code flags and the last heading.

    Args:
        doc: Open document to read without modifying it.
        code_font: The font that marks inline code, or None.
        read_panels: Whether code panels are read too (`_visible_paragraphs`).

    Returns:
        The paragraph's visible text, one code flag per character, and the
        last heading up to and including it (a paragraph whose style name
        starts with `Heading `), or None before the first heading.
    """
    styles = _StyleLookup(doc)
    result: list[tuple[str, list[bool], str | None]] = []
    heading: str | None = None
    for paragraph, text, code in _visible_paragraphs(doc.element.body, code_font, read_panels):
        style = styles.paragraph_style(Paragraph(paragraph, doc))
        if style is not None and style.name.startswith("Heading "):
            heading = " ".join(text.replace(_OBJECT, "").split()) or heading
        result.append((text, code, heading))
    return result


def _plain_paragraphs(doc: DocxDocument) -> list[tuple[str, list[bool], str | None]]:
    """The main body's shown paragraphs without object and note marks (U+FFFC).

    A footnote mark or picture is not part of the name or amount it follows
    (`가나다물산 주식회사[^1](이하 “회사”)`), so H3 and H4 read the text without
    it, and without the characters Word shows as nothing (`_ZERO_WIDTH`); the
    code flags are kept in step.
    """
    result: list[tuple[str, list[bool], str | None]] = []
    for text, code, heading in _body_paragraphs(doc, _code_font(doc)):
        if _OBJECT in text or not _ZERO_WIDTH.isdisjoint(text):
            kept = [
                index
                for index, character in enumerate(text)
                if character != _OBJECT and character not in _ZERO_WIDTH
            ]
            text = "".join(text[index] for index in kept)
            code = [code[index] for index in kept]
        result.append((text, code, heading))
    return result


def _visible_paragraphs(
    root: Any, code_font: str | None, read_panels: bool = False
) -> list[tuple[Any, str, list[bool]]]:
    """Each paragraph's visible text in document order, and which characters are code.

    Run content is decoded as the term audit decodes it (`_run_content_text`).
    A complex field's instruction is not shown, nor the result of a table of
    contents; the field state carries across paragraphs, as a TOC result does.
    The result of a `NOTEREF` field (a footnote referenced again) reads as a
    note mark (U+FFFC), like the note's first reference.

    Args:
        root: The root element of the part (or the main body).
        code_font: The font that marks inline code, or None when it does not.
        read_panels: Whether the text of code panels is read too. The checks
            that judge wording leave it out; a comparison of two documents
            reads it, since a changed code line is a change a reader sees.

    Returns:
        The paragraph element, its visible text and one code flag per character.
    """
    code_panels = set() if read_panels else set(_code_panels(root))
    paragraphs: dict[Any, list[tuple[str, bool]]] = {}
    stack: list[dict[str, Any]] = []
    # Each run's properties are read once, however many children it has.
    runs: dict[Any, tuple[bool, str | None]] = {}
    for node in root.iter():
        tag = node.tag
        if tag == _W + "p":
            paragraphs.setdefault(node, [])
        elif tag == _W + "fldChar":
            kind = node.get(qn("w:fldCharType"))
            if kind == "begin":
                stack.append({"code": [], "shown": False, "toc": False, "note": False})
            elif kind == "separate" and stack:
                field = _field_name("".join(stack[-1]["code"]))
                stack[-1]["shown"] = True
                stack[-1]["toc"] = field == "TOC"
                stack[-1]["note"] = field == "NOTEREF"
            elif kind == "end" and stack:
                stack.pop()
        elif tag == _W + "instrText" and stack and not stack[-1]["shown"]:
            stack[-1]["code"].append(node.text or "")
        if tag not in _RUN_CONTENT_TAG_SET:
            continue
        if not all(state["shown"] and not state["toc"] for state in stack):
            continue
        place = _shown_place(node, code_panels, runs)
        if place is None:
            continue
        paragraph, run, simple_note = place
        font = runs[run][1] if run is not None else None
        is_code = code_font is not None and font == code_font
        shown = _run_content_text(node)
        if shown and (simple_note or any(state["note"] for state in stack)):
            shown = _OBJECT
        paragraphs.setdefault(paragraph, []).append((shown, is_code))
    result = []
    for paragraph, pieces in paragraphs.items():
        texts: list[str] = []
        code: list[bool] = []
        # Word draws decomposed Hangul (`ᄀ`+`ᅡ`, from macOS or PDF text) as
        # the syllable it reads as, also across runs, so conjoining jamo are
        # read composed: each stretch of code or of other text at once. Other
        # characters stay as written (a compatibility ideograph is not NFC).
        for is_code, group in itertools.groupby(pieces, key=lambda item: item[1]):
            piece = "".join(_visible(text) for text, _ in group)
            if _JAMO_RE.search(piece):
                piece = _JAMO_RE.sub(lambda jamo: unicodedata.normalize("NFC", jamo.group()), piece)
            texts.append(piece)
            code.extend([is_code] * len(piece))
        result.append((paragraph, "".join(texts), code))
    return result


def _code_panels(root: Any) -> list[Any]:
    """The tables the renderer drew as code panels, in document order."""
    return list(_iter_code_panels(root))


def _iter_code_panels(root: Any) -> Iterator[Any]:
    """Each table the renderer drew as a code panel, once, in document order."""
    seen: set[Any] = set()
    for mark in root.iter(qn("w:bookmarkStart")):
        if (mark.get(qn("w:name")) or "").startswith(_CODE_BLOCK_BOOKMARK_PREFIX):
            table = next(mark.iterancestors(qn("w:tbl")), None)
            if table is not None and table not in seen:
                seen.add(table)
                yield table


def _code_panel_font(root: Any) -> str | None:
    """The font of the first run of the first code panel that names one."""
    for panel in _iter_code_panels(root):
        for fonts in panel.iter(qn("w:rFonts")):
            font = fonts.get(qn("w:ascii"))
            if isinstance(font, str) and font:
                return font
    return None


def _field_name(instruction: str) -> str:
    """A field instruction's first word in capitals (`TOC`, `NOTEREF`), or ``."""
    words = instruction.split()
    return words[0].upper() if words else ""


def _shown_place(
    node: Any, code_panels: set[Any], runs: dict[Any, tuple[bool, str | None]]
) -> tuple[Any, Any, bool] | None:
    """The paragraph and run of shown run content, or None when it is not read.

    Args:
        node: A run-content element.
        code_panels: Tables the renderer drew as code panels.
        runs: Each run read so far, mapped to whether it is hidden and its
            font (`_run_properties`); filled here.

    Returns:
        The nearest paragraph and run, and whether the content is the result
        of a simple `NOTEREF` field; or None for content in a code panel, a
        hidden run, deleted or moved-away content, the unread branch of
        `mc:AlternateContent` or the result of a simple TOC field.
    """
    paragraph = run = None
    note = False
    for ancestor in node.iterancestors():
        tag = ancestor.tag
        if ancestor in code_panels or tag in _REMOVED_CONTENT or _unread_branch(ancestor):
            return None
        if tag == _W + "fldSimple":
            field = _field_name(ancestor.get(qn("w:instr")) or "")
            if field == "TOC":
                return None
            note = note or field == "NOTEREF"
        if tag == _W + "r" and run is None and paragraph is None:
            run = ancestor
            properties = runs.get(run)
            if properties is None:
                properties = runs[run] = _run_properties(run)
            if properties[0]:
                return None
        elif tag == _W + "p" and paragraph is None:
            paragraph = ancestor
    return None if paragraph is None else (paragraph, run, note)


def _run_properties(run: Any) -> tuple[bool, str | None]:
    """Whether a run is hidden, and the ASCII font it names (or None)."""
    properties = run.find(qn("w:rPr"))
    if properties is None:
        return False, None
    hidden = properties.find(qn("w:vanish"))
    fonts = properties.find(qn("w:rFonts"))
    return (
        hidden is not None and hidden.get(qn("w:val"), "true") not in _OFF_VALUES,
        fonts.get(qn("w:ascii")) if fonts is not None else None,
    )


def _context(text: str, start: int, end: int) -> str:
    """A finding's context: its window, cut from the paragraph with its numbers masked.

    The edge of a window can fall inside a registration number, and the piece
    left has no shape that `mask_identifiers` could recognise afterwards. The
    digits are therefore masked before the cut, each in its place
    (`_listed_masked`), so that no cut can show one.
    """
    return _window(_listed_masked(text), start, end)


def _window(text: str, start: int, end: int) -> str:
    """Up to 30 characters on each side of `text[start:end]`, with `…` where cut."""
    before = text[max(0, start - _CONTEXT_CHARS) : start]
    after = text[end : end + _CONTEXT_CHARS]
    context = (
        ("…" if start > _CONTEXT_CHARS else "")
        + before
        + text[start:end]
        + after
        + ("…" if end + _CONTEXT_CHARS < len(text) else "")
    )
    return " ".join(context.replace(_OBJECT, "").split())


def _touches_code(code: list[bool], start: int, end: int) -> bool:
    """Whether the first or last character of a span is code."""
    return code[start] or code[end - 1]


# ═══════════════════════════════════════════════════════════════════════════════
# UNRESOLVED MARKERS (hangeul-gosu review H1)
# ═══════════════════════════════════════════════════════════════════════════════

# What an author leaves for a condition still to be confirmed: the authoring
# skill's `[확인 필요: 항목]` (also `[항목 확인 필요]`), a bracket that ends in
# `확인` (`[발행처 확인]`), and a run of two or more `○` (`○○ 영역`). A bracket
# is read only when it closes, so an unclosed one is read once.
_UNRESOLVED_MARKER_RE = re.compile(
    r"\[(?=[^\[\]\n]*+\])(?:[^\[\]\n]*?확인\s*필요[^\[\]\n]*+\]|[^\[\]\n]*확인\])|○{2,}"
)
_MARKER_PARTS = {
    CT.WML_FOOTNOTES: "footnotes",
    CT.WML_ENDNOTES: "endnotes",
    CT.WML_HEADER: "header",
    CT.WML_FOOTER: "footer",
}


def unresolved_markers(doc: DocxDocument) -> list[Finding]:
    """List the unresolved markers a reader sees in a document (review H1).

    The text is read as Word shows it, so a marker written with escapes or
    split by emphasis is listed as it reads (owner decision, 2026-12-09), as
    is one in full-width brackets (`［확인 필요: …］`), given as shown.
    Decomposed Hangul is read composed (`_visible_paragraphs`).
    Code is not read: code panels (by the renderer's bookmark) and inline code
    (`_code_font`). A marker whose first or last character is code is not
    listed. Field instructions, the table of contents (whose entries repeat
    the headings), hidden, deleted or moved-away text, the unread branch of
    `mc:AlternateContent` and text inside pictures and alt text are not read
    either. Markers in headers and footers are listed once for the same text,
    however many sections repeat them.

    Args:
        doc: Open document to read without modifying it.

    Returns:
        One entry per marker in the order main body, notes, headers and
        footers: the marker as shown, its part, the last heading before it in
        the main body (or None) and up to 30 characters of text on each side.
    """
    code_font = _code_font(doc)
    found: list[Finding] = []
    for text, code, heading in _body_paragraphs(doc, code_font):
        found.extend(_markers_in(text, code, "body", heading))
    parts = sorted(
        (
            (list(_MARKER_PARTS).index(part.content_type), str(part.partname), part)
            for part in doc.part.package.parts
            if part.content_type in _MARKER_PARTS
        ),
        key=lambda item: (item[0], item[1]),
    )
    # Header and footer markers listed so far, by part, marker and context as
    # shown: a set, so that a header of many markers is read in linear time.
    repeated: set[tuple[str, str, str]] = set()
    for _, _, part in parts:
        root = getattr(part, "element", None)
        if root is None:
            root = _parse_xml_part(part.blob)
            if root is None:
                continue
        label = _MARKER_PARTS[part.content_type]
        once = repeated if label in ("header", "footer") else None
        for _, text, code in _visible_paragraphs(root, code_font):
            found.extend(_markers_in(text, code, label, None, once))
    return found


def _markers_in(
    text: str,
    code: list[bool],
    part: str,
    heading: str | None,
    repeated: set[tuple[str, str, str]] | None = None,
) -> list[Finding]:
    """The unresolved markers of one paragraph's visible text.

    Args:
        text: The paragraph's visible text.
        code: One code flag per character of `text`.
        part: Where the paragraph stands (`body`, `footnotes`, `header`, ...).
        heading: The last heading before it in the main body, if any.
        repeated: The markers listed so far that are listed once (those of
            headers and footers), to which this paragraph's are added; None
            where every marker is listed.

    Returns:
        One entry per marker whose first and last characters are not code.
    """
    markers: list[Finding] = []
    # Full-width brackets read as ASCII (`［확인 필요: 기준금리］`); the fold
    # keeps the length, and the marker is given as shown.
    for match in _UNRESOLVED_MARKER_RE.finditer(text.translate(_DIGITS)):
        start, end = match.span()
        if _touches_code(code, start, end):
            continue
        if repeated is not None:
            # Compared as shown: two numbers that differ are masked alike.
            key = (part, text[start:end], _window(text, start, end))
            if key in repeated:
                continue
            repeated.add(key)
        markers.append(
            {
                "marker": text[start:end],
                "part": part,
                "heading": heading,
                "context": _context(text, start, end),
            }
        )
    return markers


# ═══════════════════════════════════════════════════════════════════════════════
# OFFICE-LETTER NOTATION (hangeul-gosu review H3)
# ═══════════════════════════════════════════════════════════════════════════════

# Rules of the 「행정업무운영 편람」 and 「행정업무의 운영 및 혁신에 관한 규정
# 시행규칙」 제2조: a date is digits, each followed by a period, with a space
# after every period but the last and no leading zero (2026. 3. 2.); a period
# of time joins its tilde to both sides; a time is 24-hour `HH:MM`; an amount
# after `금` is followed by its reading in Hangul in parentheses; attachments
# follow `붙임`. The regulation binds only administrative bodies (roadmap,
# §E7), so a date spelled out with 년·월·일 is listed only when the same
# letter also writes a date in digits: one letter, one form.

# What may follow the last number of a date written without its last period:
# the end of the word, or particles (`2026. 12. 31까지`). A counter after it
# (`2026. 3/4분기`, `2026. 10. 2주차`, `2026. 3. 1차`, `2026. 1학기`) makes it no date.
_DATE_PARTICLES = (
    r"(?:까지|부터|부로|에서|에|의|은|는|으로|로|와|과|자|이후|이전|이내|이|가|을|를|도"
    r"|중|말|초|경|께|쯤|현재|기준)+(?![가-힣])"
)


def _date_end(stops: str) -> str:
    """The last period of a date, or what may follow its last number instead."""
    return (
        r"(?:(?P<end>\s*\.)|"
        r"(?=$|[^\w" + stops + r"]|" + _DATE_PARTICLES + r"))"
        r"(?!\d)(?!\.\d)"
    )


# A date in digits: a year from 1900 to 2099, a month and an optional day.
# A period followed by a digit continues a number (2026.3.2.1), not a date.
_NUMERIC_DATE_RE = re.compile(
    r"(?<![\d.,A-Za-z])(?P<year>(?:19|20)\d{2})(?P<gap>\s*)\.\s*(?P<month>\d{1,2})"
    r"(?:\s*\.\s*(?P<day>\d{1,2}))?" + _date_end("/")
)
# The second date of a period may leave out its year (`2026. 3. 2.(월)~12. 31.`).
_PERIOD_END_RE = re.compile(
    r"(?:\s*\([^()\n]{1,3}\))?\s*[~∼～〜]\s*(?!(?:19|20)\d{2}\s*\.)"
    r"(?P<date>(?P<month>\d{1,2})\s*\.\s*(?P<day>\d{1,2})" + _date_end("/:") + r")"
)
# A date spelled with 년·월·일: two of year, month and day at least. A time or
# another number may follow it (`2027년 1월 12일 14:00`, `2026년 3월 2일 3일간`);
# a year and month are no date before a day that is not read (`2026년 12월
# 123일`, `2026년 12월 1~10일`).
_SPELLED_DATE_RE = re.compile(
    r"(?<![\d가-힣])(?:(?P<year>(?:19|20)\d{2})\s*년\s*)?(?P<month>\d{1,2})\s*월"
    r"(?:\s*(?P<day>\d{1,2})\s*일|(?!\s*+\d{1,3}\s*+(?:[~∼～〜\-–,·]\s*+\d{1,3}\s*+)*+일))"
    r"(?!\d)"
)
# A tilde with a space on either side (`gap`) after the end of a date, with
# or without its weekday (`2026. 3. 2.(월) ~ 12. 31.(목)`, `2026. 3. 2. (월요일)
# ~ 6. 30.`, `2026.3.2 ~ 2026.12.31`); a date is one the date rule reads, or a
# month and day without the year written `3. 2.` or before a weekday
# (`3.2.(월)`), not `1. ~ 3.` or `3.2. ~ 4.1.`.
_RANGE_GAP_RE = re.compile(
    r"(?:\s?\([월화수목금토일](?:요일)?\))?(?P<gap>\s++[~∼～〜]\s*+|[~∼～〜]\s++)(?=\d)"
)
_SHORT_DATE_RE = re.compile(
    r"(?<![\d.,A-Za-z])(?P<month>\d{1,2})\.(?:\s++(?P<day>\d{1,2})\.|"
    r"(?P<tight_day>\d{1,2})\.(?=\s?\([월화수목금토일]))"
)
# The same after an `HH:MM` time (`14:00 ~ 16:00`).
_TIME_GAP_RE = re.compile(r"\d:[0-5]\d(?P<gap>\s++[~∼～〜]\s*+|[~∼～〜]\s++)(?=\d)")
# The particles and endings after a reused name (H4) or after `반`: a
# particle or the copula, which may take one or two more endings, and then no
# Hangul. The copula `인` and `임` take no further ending there (`사업시행계획인가`,
# `신탁재산임대` are other words), except `임` before a particle (`…임을`).
_REUSE_PARTICLES = (
    "으로부터|로부터|에게서|에서|에게|께서|한테|으로써|로써|으로서|로서|으로|보다|처럼|까지|부터"
    "|마저|조차|밖에|만큼|입니다|이오니|이오며|이었|이므로|이지만|이어서|이에요|이나|이며|이고"
    "|이다|이라|이란|이면|이든|이니|이어|이요|인데|인바|라는|라고|라서|란|였|은|는|이|가|을|를"
    "|의|에|께|와|과|로|도|만|나|며|고|라|면"
)
_REUSE_ENDINGS = (
    "습니다|는데|으며|으나|으니|으므로|에요|까지|부터|조차|마저|은|는|도|만|의|이|가|을|를|에|서"
    "|과|와|다|고|며|라|란|면|나|든|야|로|게|께|음|요"
)
_COPULA = r"인|임(?:을|이|에|은|도|과|에도)?"
# What may follow a word of a time (`반`, a spaced `시`) when it is that
# word: the end of the word, or a particle, the copula or their endings and
# then no Hangul (`반까지만`, `반이오니`, `시부터`).
_WORD_END = (
    r"(?=$|[^가-힣]|(?:(?:"
    + _REUSE_PARTICLES
    + r"|경|쯤)(?:"
    + _REUSE_ENDINGS
    + r"|입니다){0,2}|"
    + _COPULA
    + r")(?![가-힣]))"
)
# A list or range of counted numbers after the last number of a date makes
# it no date either: the next number is larger and its counter, perhaps with
# `분`, `별` or `용`, ends the word or takes a particle or the copula
# (`2026. 3·4분기`, `2027. 1~2주차`, `2026. 1, 2학기`, `2026. 2·3차년도인 경우`,
# `2026. 3·4분기별`; not `2026. 12. 10, 2차` or `2026. 12. 10, 2회의실`).
# `_numeric_date` checks it.
_COUNTED_LIST_RE = re.compile(
    r"\s*+[·・~∼～〜,\-–]\s*+(?P<number>\d{1,2})\s*+"
    r"(?:분기|반기|주차|회차|차년도|년차|주|학기|차|기|회|Q)(?![A-Za-z])(?:분|별|용)?(?:"
    + _DATE_PARTICLES
    + r"|엔(?![가-힣])|"
    + _WORD_END
    + r")"
)
# `오후 3시`, `오후 3시 30분`, `오후 3시 반` and `PM 3:30`. `시` follows the
# hour directly, or after a space as a word of its own (`오후 2 시에`; `PM10
# 시료` is no time); `반` is half past unless Hangul other than a particle,
# the copula or their endings follows (`반드시`, `반입 예정` are other words).
_HALF_HOUR = r"\s*(?P<half_hour>반)" + _WORD_END
# Morning and afternoon: `AM`, `PM`, `a.m.`, `P.M.`, `P.M`, `p. m.`. Run
# straight into two digits or a decimal it is fine dust (`PM10 시도`, `PM2.5`).
_HALF_LATIN = r"AM|PM|am|pm|[AaPp]\.\s?[Mm]\.?"
_HALF_DAY_TIME_RE = re.compile(
    r"(?<![가-힣A-Za-z])(?P<half>오전|오후|(?:" + _HALF_LATIN + r")(?!\d\d(?![:\d])|\d\.\d))"
    r"\s*(?P<hour>\d{1,2})"
    r"(?:(?:시|\s+시" + _WORD_END + r")(?:\s*(?P<minute>\d{1,2})\s*분|" + _HALF_HOUR + r")?(?!간)"
    r"|:(?P<colon_minute>\d{2})(?!\d))"
)
# `3:30 PM`, `11:00 p.m.`, `3:30 P.M.`.
_TRAILING_HALF_TIME_RE = re.compile(
    r"(?<![\d:.])(?P<hour>\d{1,2}):(?P<minute>\d{2})\s*"
    r"(?P<half>" + _HALF_LATIN + r")(?![A-Za-z])"
)
# A word for morning or afternoon; `PM10`, `PM2.5` and `AM/PM` are none.
_HALF_DAY_WORD_RE = re.compile(
    r"(?<![가-힣A-Za-z])(?:오전|오후)|(?<![A-Za-z/])(?:" + _HALF_LATIN + r")(?![A-Za-z\d/])"
)
# A one-digit hour (`9:00`); a thousands group after it is a scale (`1:25,000`).
_ONE_DIGIT_HOUR_RE = re.compile(
    r"(?<![\d:.])(?P<hour>\d):(?P<minute>[0-5]\d)(?![\d:]|,\d{3}(?!\d))"
)
# The end of a range from a morning or afternoon time written with a 10 or
# 11 hour (`오후 7:00~10:00`, which ends at 22:00).
_TWO_DIGIT_END_RE = re.compile(r"(?P<hour>1[01]):(?P<minute>[0-5]\d)(?![\d:])")
_RANGE_MARK_RE = re.compile(r"\s*+[~∼～〜\-–]\s*+")
_NUMERALS = "영일이삼사오육칠팔구십백천만억조경"
# An amount after `금` (or `일금`) in digits, in groups with 만/억/조 and an
# optional 십/백/천 (`금113,560원`, `금 3억 원`, `금 1억 2천만원`), and the
# reading in Hangul that follows it in parentheses, if any. The `일` of `1일 금`
# (per day) is not part of it. Every run is possessive: no backtracking.
_AMOUNT_NUMBER = r"(?:\d{1,3}(?:,\d{3})++(?!\d)|\d++)"
# A group before 만/억/조 or 원: numbers with 십/백/천, the last perhaps bare
# (`5천3백`, `2천 500`).
_AMOUNT_PART = (
    _AMOUNT_NUMBER
    + r"(?:\s*+[십백천](?:\s*+"
    + _AMOUNT_NUMBER
    + r"\s*+[십백천])*+(?:\s*+"
    + _AMOUNT_NUMBER
    + r")?)?"
)
# A reading is a word of its own (`(오만원권 1매)` is none) and closes the
# parenthesis or a comma follows it; one followed by other words
# (`(이천원 인상분 포함)`) is a note when its value differs.
_AMOUNT_RE = re.compile(
    r"(?P<written>(?:(?<![\d가-힣])일\s?금|(?<![가-힣])금|(?<=\d일)금)\s*+"
    r"(?P<amount>" + _AMOUNT_PART + r"(?:\s*+[만억조](?:\s*+" + _AMOUNT_PART + r")?)*+)\s*+원)"
    r"(?:\s*+\(\s*+(?:일?금\s*+)?(?P<reading>[" + _NUMERALS + r"][" + _NUMERALS + r"\s]*+)원"
    r"(?:\s*+정)?(?![가-힣])(?P<closed>\s*+[),])?)?"
)
# One piece of an amount: a number and its 십/백/천, or a 만/억/조.
_AMOUNT_PIECE_RE = re.compile(r"([\d,]+)\s*([십백천]?)|([만억조])")
# A weekday ending a list or range before `금`, which is Friday (`월~금 5,000원`).
_WEEKDAY_BEFORE_RE = re.compile(r"(?<![\d가-힣])[월화수목금토일]\s*[~∼～〜·・/,]\s*$")
_ATTACHMENT_LABEL_RE = re.compile(r"^\s*(?:※\s*)?(?P<label>첨부|별첨)\s*(?:\d+\s*)?[:：]")

_DATE_REASON = (
    "write a date as digits each followed by a period, with a space after each "
    "period but the last and no leading zero"
)
_SPELLED_REASON = "this letter also writes dates in digits; use one form"
_RANGE_REASON = "join the tilde of a period to the dates on both sides"
_TIME_REASON = "write a time in 24 hours as HH:MM"
_AMOUNT_REASON = "follow an amount with its reading in Hangul in parentheses"
_READING_REASON = "the reading in Hangul does not match the amount in digits"
_ATTACHMENT_REASON = (
    "list attachments under the frontmatter `attachments:`; the letter writes them after `붙임`"
)

# Word's no-break space (Ctrl+Shift+Space, HWP's 묶음 빈칸) reads as a space.
_NO_BREAK_SPACE = "\u00a0"
_HANGUL_DIGITS = "영일이삼사오육칠팔구"
_SMALL_UNITS = ("", "십", "백", "천")
_LARGE_UNITS = ("", "만", "억", "조", "경")
_UNIT_POWERS = {"": 0, "만": 4, "억": 8, "조": 12}
_SMALL_POWERS = {"": 0, "십": 1, "백": 2, "천": 3}
# The most digits an amount can have and still be read (below 10^20).
_MAX_AMOUNT_DIGITS = 4 * len(_LARGE_UNITS)

_Span = tuple[int, int, str, str, str | None]


def office_notation(doc: DocxDocument) -> list[Finding]:
    """List an office letter's notation that differs from the 편람 (review H3).

    Read the main body as Word shows it without footnote marks, pictures and
    zero-width characters (`unresolved_markers` describes what is not read);
    text whose first or last character is code is skipped. A decimal digit of
    any script reads as its ASCII digit, and a full-width mark as its ASCII
    mark (`２０２６．３．２．` → `2026. 3. 2.`). The runner calls this for the
    `office-letter` profile only.

    Args:
        doc: Open document to read without modifying it.

    Returns:
        One entry per finding in reading order: the rule (`date`, `range`,
        `time`, `amount`, `attachment`), the text as shown, the expected form
        when it can be worked out (or None), the reason, the last heading
        before it (or None) and up to 30 characters of text on each side.
    """
    # Digits of every script read as ASCII digits (`２０２６.３.２.`); the
    # length is kept, so spans fit the shown text.
    paragraphs = [
        (text, text.translate(_DIGITS), code, heading)
        for text, code, heading in _plain_paragraphs(doc)
    ]
    writes_digits = any(
        _numeric_date(match) is not None and not _touches_code(code, *match.span())
        for _, folded, code, _ in paragraphs
        for match in _NUMERIC_DATE_RE.finditer(folded)
    )
    found: list[Finding] = []
    for text, folded, code, heading in paragraphs:
        spans = [
            *_date_spans(folded, writes_digits),
            *_time_spans(folded),
            *_amount_spans(folded),
            *_range_spans(folded),
        ]
        attachment = _ATTACHMENT_LABEL_RE.match(text)
        if attachment is not None:
            spans.append((*attachment.span("label"), "attachment", _ATTACHMENT_REASON, "붙임"))
        for start, end, rule, reason, expected in sorted(spans, key=lambda span: span[:2]):
            if _touches_code(code, start, end):
                continue
            found.append(
                {
                    "rule": rule,
                    "text": text[start:end],
                    "expected": expected,
                    "reason": reason,
                    "heading": heading,
                    "context": _context(text, start, end),
                }
            )
    return found


class _DigitFold(dict[int, int]):
    """`str.translate` table that reads a decimal digit of any script as ASCII,
    and a full-width form of an ASCII mark or letter as that character
    (`２０２６．３．２．`, `９：００`, `（금오천원）`). The full-width tilde stays,
    as a range's expected form keeps the tilde written."""

    def __missing__(self, code: int) -> int:
        character = chr(code)
        value = code
        if character.isdecimal() and not character.isascii():
            value = ord(str(unicodedata.decimal(character)))
        elif 0xFF01 <= code <= 0xFF5D:
            value = code - 0xFEE0
        self[code] = value
        return value


_DIGITS = _DigitFold()


def _range_spans(text: str) -> list[_Span]:
    """Spaced tildes after the end of a date or an `HH:MM` time."""
    ends = {match.end() for match in _NUMERIC_DATE_RE.finditer(text) if _numeric_date(match)}
    for match in _NUMERIC_DATE_RE.finditer(text):
        if match["day"] is not None and _numeric_date(match) is not None:
            period_end = _PERIOD_END_RE.match(text, match.end())
            if period_end is not None and not _counted_list_follows(period_end):
                ends.add(period_end.end("date"))
    for match in _SHORT_DATE_RE.finditer(text):
        day = match["day"] or match["tight_day"]
        if _date_text(None, match["month"], day) is not None:
            ends.add(match.end())
    gaps = {
        gap.span("gap")
        for gap in (_RANGE_GAP_RE.match(text, end) for end in ends)
        if gap is not None
    }
    gaps.update(match.span("gap") for match in _TIME_GAP_RE.finditer(text))
    return [
        (start, end, "range", _RANGE_REASON, text[start:end].strip()) for start, end in sorted(gaps)
    ]


def _counted_list_follows(match: re.Match[str]) -> bool:
    """Whether a larger counted number follows a date's last number (`2026. 3·4분기`)."""
    if match["end"] is not None:
        return False
    after = _COUNTED_LIST_RE.match(match.string, match.end())
    last = match["day"] or match["month"]
    return after is not None and int(after["number"]) > int(last)


def _date_spans(text: str, writes_digits: bool) -> list[_Span]:
    """Dates in digits not in the 편람 form, and spelled dates in a letter that mixes."""
    spans: list[_Span] = []
    for match in _NUMERIC_DATE_RE.finditer(text):
        expected = _numeric_date(match)
        if expected is None:
            continue
        if match.group().replace(_NO_BREAK_SPACE, " ") != expected:
            spans.append((*match.span(), "date", _DATE_REASON, expected))
        if match["day"] is None:
            continue
        period_end = _PERIOD_END_RE.match(text, match.end())
        if period_end is not None and not _counted_list_follows(period_end):
            end_expected = _date_text(None, period_end["month"], period_end["day"])
            written = period_end["date"].replace(_NO_BREAK_SPACE, " ")
            if end_expected is not None and written != end_expected:
                spans.append((*period_end.span("date"), "date", _DATE_REASON, end_expected))
    if writes_digits:
        for match in _SPELLED_DATE_RE.finditer(text):
            if match["year"] is None and match["day"] is None:
                continue
            expected = _date_text(match["year"], match["month"], match["day"])
            if expected is not None:
                spans.append((*match.span(), "date", _SPELLED_REASON, expected))
    return spans


def _time_spans(text: str) -> list[_Span]:
    """Times not written in 24 hours as `HH:MM`.

    A morning or afternoon time gives its 24-hour form. The end of a range
    from such a time, right after it across a range mark, is the first clock
    time not before its start (`오후 2:00~4:00` ends at 16:00, `오전 11:00~1:00`
    at 13:00, `오후 7:00~10:00` at 22:00), or has no form when it would end the
    next day; a 10 or 11 hour there is listed only when that form differs.
    Any other one-digit hour gives `0H:MM`, or no form when a morning or
    afternoon word stands in the same paragraph.
    """
    spans: list[_Span] = []
    half_day = [
        (*match.span(), _clock(match["half"], match["hour"], _minute(match)))
        for match in _HALF_DAY_TIME_RE.finditer(text)
    ]
    starts = [start for start, _, _ in half_day]
    # Spans of times with a half of the day, in order, and their 24-hour forms.
    taken = sorted(
        half_day
        + [
            (*match.span(), _clock(match["half"], match["hour"], match["minute"]))
            for match in _TRAILING_HALF_TIME_RE.finditer(text)
            if not _overlaps(half_day, starts, *match.span())
        ]
    )
    spans.extend((start, end, "time", _TIME_REASON, clock) for start, end, clock in taken)
    starts = [start for start, _, _ in taken]
    # Where the range mark after each such time ends (-1 without one); each
    # mark is read once, so a long run of spaces is not read again.
    mark_ends: list[int] = []
    for _, end, clock in taken:
        mark = _RANGE_MARK_RE.match(text, end)
        mark_ends.append(-1 if mark is None else mark.end())
        if mark is None or clock is None:
            continue
        later = _TWO_DIGIT_END_RE.match(text, mark.end())
        if later is None or _overlaps(taken, starts, *later.span()):
            continue
        end_form = _range_end(clock, int(later["hour"]), int(later["minute"]))
        if end_form is not None and end_form != later.group():
            spans.append((*later.span(), "time", _TIME_REASON, end_form))
    has_half = taken != [] or _HALF_DAY_WORD_RE.search(text) is not None
    for match in _ONE_DIGIT_HOUR_RE.finditer(text):
        index = bisect.bisect_right(starts, match.start()) - 1
        if index >= 0 and match.start() < taken[index][1]:
            continue
        expected: str | None = f"0{int(match['hour'])}:{match['minute']}"
        if has_half:
            expected = None
            if index >= 0 and mark_ends[index] == match.start():
                expected = _range_end(taken[index][2], int(match["hour"]), int(match["minute"]))
        spans.append((*match.span(), "time", _TIME_REASON, expected))
    return spans


def _minute(match: re.Match[str]) -> str | None:
    """The minutes of a morning or afternoon time: digits, `반` (30) or none."""
    return match["minute"] or match["colon_minute"] or ("30" if match["half_hour"] else None)


def _overlaps(
    spans: list[tuple[int, int, str | None]], starts: list[int], start: int, end: int
) -> bool:
    """Whether `start:end` overlaps one of sorted, non-overlapping `spans`."""
    index = bisect.bisect_right(starts, start) - 1
    if index >= 0 and spans[index][1] > start:
        return True
    return index + 1 < len(spans) and spans[index + 1][0] < end


def _range_end(start: str | None, hour: int, minute: int) -> str | None:
    """The 24-hour end of a range that starts at `start` and ends at `hour:minute`.

    The end is the first of `hour` and `hour + 12` that is not before the
    start, or None when neither is (the range would end the next day).
    """
    if start is None:
        return None
    start_minutes = int(start[:2]) * 60 + int(start[3:])
    for candidate in (hour, hour + 12):
        if candidate * 60 + minute >= start_minutes:
            return f"{candidate:02d}:{minute:02d}"
    return None


def _amount_spans(text: str) -> list[_Span]:
    """Amounts after `금` without a reading in Hangul, or with a reading that differs.

    A reading that cannot be told (`금오오천원`) differs. A reading of another
    value followed by more words in its parenthesis (`(이천원 인상분 포함)`) is
    a note, so the amount has no reading.
    """
    spans: list[_Span] = []
    for match in _AMOUNT_RE.finditer(text):
        if _WEEKDAY_BEFORE_RE.search(text, max(0, match.start() - 12), match.start()):
            continue
        groups = _amount_groups(match["amount"])
        value = _amount_value(groups)
        reading = _hangul_amount(value) if value is not None else None
        expected = None
        if reading is not None:
            written = "".join(
                "".join(f"{int(number):,}{small}" for number, small in pieces) + large
                for pieces, large in groups
            )
            expected = f"금{written}원(금{reading}원)"
        if match["reading"] is None:
            spans.append((*match.span(), "amount", _AMOUNT_REASON, expected))
        elif value is None or _hangul_value(match["reading"]) == value:
            continue
        elif match["closed"] is None:
            spans.append((*match.span("written"), "amount", _AMOUNT_REASON, expected))
        else:
            spans.append((*match.span(), "amount", _READING_REASON, expected))
    return spans


def _amount_groups(amount: str) -> list[tuple[list[tuple[str, str]], str]]:
    """An amount's groups: their numbers (commas and leading zeros dropped) with
    십/백/천, and the 만/억/조 that ends each (`` for the last)."""
    groups: list[tuple[list[tuple[str, str]], str]] = []
    pieces: list[tuple[str, str]] = []
    for number, small, large in _AMOUNT_PIECE_RE.findall(amount):
        if large:
            groups.append((pieces, large))
            pieces = []
        else:
            pieces.append((number.replace(",", "").lstrip("0") or "0", small))
    if pieces:
        groups.append((pieces, ""))
    return groups


def _amount_value(groups: list[tuple[list[tuple[str, str]], str]]) -> int | None:
    """The amount in 원 its groups say (`1억 2천5백만` → 125,000,000).

    Each unit is smaller than the one before it, and a later group or piece
    stays below the unit before it (`5천3백`, `2천 500`, `1억 2천만`).

    Returns:
        The amount, or None when it is zero, has too many digits to read, or
        its units do not descend or overlap (`금 1만 2만원`, `금 2천 3천원`,
        `금 2천 5,000원`, `금 1억 20000만원`).
    """
    total = 0
    last_large: int | None = None
    for pieces, large in groups:
        large_power = _UNIT_POWERS[large]
        if last_large is not None and large_power >= last_large:
            return None
        group = 0
        last_small: int | None = None
        for number, small in pieces:
            small_power = _SMALL_POWERS[small]
            if len(number) + small_power + large_power > _MAX_AMOUNT_DIGITS:
                return None
            if last_small is not None and len(number) + small_power > last_small:
                return None
            group += int(number) * 10**small_power
            last_small = small_power
        if last_large is not None and len(str(group)) > last_large - large_power:
            return None
        total += group * 10**large_power
        last_large = large_power
    return total if 0 < total < 10**_MAX_AMOUNT_DIGITS else None


def _hangul_value(reading: str) -> int | None:
    """The amount a reading in Hangul says (`일십일만삼천오백육십` → 113560).

    A bare 십, 백, 천 or 만 counts one (`백만` is 1,000,000). Returns None for
    a reading that cannot be told (two digits in a row), which the caller
    lists as a reading that differs.
    """
    small = dict(zip(_SMALL_UNITS[1:], (10, 100, 1000), strict=True))
    total = group = 0
    digit: int | None = None
    for char in reading:
        if char.isspace():
            continue
        if char in _HANGUL_DIGITS:
            if digit is not None:
                return None
            digit = _HANGUL_DIGITS.index(char)
        elif char in small:
            group += (1 if digit is None else digit) * small[char]
            digit = None
        else:
            group += digit or 0
            total += (group or 1) * 10 ** (4 * _LARGE_UNITS.index(char))
            group, digit = 0, None
    return total + group + (digit or 0)


def _numeric_date(match: re.Match[str]) -> str | None:
    """The 편람 form of a date written in digits, or None when it is no date.

    A year and month alone joined by one period without spaces (`2026.12`) is
    read as a decimal number, not a date, and a last number followed by a
    larger counted one (`2026. 3·4분기`) as a counted list.
    """
    if match["day"] is None and match["end"] is None and not match["gap"]:
        if "." in match.group() and not re.search(r"\.\s", match.group()):
            return None
    if _counted_list_follows(match):
        return None
    return _date_text(match["year"], match["month"], match["day"])


def _date_text(year: str | None, month: str, day: str | None) -> str | None:
    """`2026. 3. 2.`, `2026. 3.` or `3. 2.` for a valid month and day, else None."""
    month_number = int(month)
    if not 1 <= month_number <= 12:
        return None
    parts = [str(int(year))] if year else []
    parts.append(str(month_number))
    if day is not None:
        day_number = int(day)
        if not 1 <= day_number <= 31:
            return None
        parts.append(str(day_number))
    return " ".join(f"{part}." for part in parts)


def _clock(half: str, hour: str, minute: str | None) -> str | None:
    """The 24-hour `HH:MM` of a morning or afternoon time, or None when invalid."""
    hour_number = int(hour)
    minute_number = int(minute) if minute else 0
    if not 1 <= hour_number <= 12 or not 0 <= minute_number <= 59:
        return None
    afternoon = half == "오후" or half[0] in "Pp"
    hour_number = hour_number % 12 + (12 if afternoon else 0)
    return f"{hour_number:02d}:{minute_number:02d}"


def _hangul_amount(amount: int) -> str | None:
    """Read an amount in Hangul as the 편람 does (113,560 → 일십일만삼천오백육십).

    Every digit is read, `일` included, so that no digit can be added later.

    Returns:
        The reading, or None for zero or an amount of 10^20 or more.
    """
    if amount <= 0 or amount >= 10**_MAX_AMOUNT_DIGITS:
        return None
    groups: list[str] = []
    for large in _LARGE_UNITS:
        amount, group = divmod(amount, 10000)
        reading = ""
        for place, small in enumerate(_SMALL_UNITS):
            digit = group // 10**place % 10
            if digit:
                reading = _HANGUL_DIGITS[digit] + small + reading
        if reading:
            groups.append(reading + large)
        if not amount:
            break
    return "".join(reversed(groups))


# ═══════════════════════════════════════════════════════════════════════════════
# DEFINED SHORT NAMES (hangeul-gosu review H4)
# ═══════════════════════════════════════════════════════════════════════════════

# `(이하 “회사”)`, `(이하 '회사'라 한다.)`, `(이하, “갑” 또는 “회사”라고 함)`,
# `(이하 본 계약에서 “차주”라 합니다)`, `(서울특별시 소재, 이하 “전자”)`.
# A short name stands in quotation marks (“” "" ‘’ '' 「」 『』); `(이하 같다)`
# and other unquoted forms define nothing, nor does a quoted name followed by
# words outside this closed list (`(이하 “담보”와 같다)`). Every space run is
# possessive, so text that almost matches is given up at once.
_QUOTED = r"[“\"‘'「『][^“”\"‘’'「」『』()\n]{1,30}[”\"’'」』]"
_UNMARKED = r"[^()\n“”\"‘’'「」『』]"
# The text before `이하` may hold parentheses of its own, not nested (`주소: …
# 10(라마동 123-45, 가나다타워 21층), 이하`); `_definitions` reads it only when
# it is at most `_MAX_LEAD` characters long.
_MAX_LEAD = 80
_LEAD_PIECE = r"(?:" + _UNMARKED + r"|\(" + _UNMARKED + r"{0,80}+\))"
_DEFINITION_RE = re.compile(
    r"\(\s*+(?P<before>" + _LEAD_PIECE + r"{0,80}?,\s*+)?이하\s*+,?\s*+"
    r"(?P<lead>" + _UNMARKED + r"{0,15}?(?:에서|하여)\s*+,?\s*+)?"
    r"(?P<shorts>" + _QUOTED + r"(?:\s*+(?:,|및|또는|혹은)\s*+" + _QUOTED + r")*+)"
    r"(?:\s*+(?:이?라고?|으?로)\s*+(?:(?P<verb>약칭|정의|통칭|총칭|지칭|칭)\s*+)?"
    r"(?:한다|합니다|함|하며|하고|부른다|부름))?\s*+\.?\s*+\)"
)
# A short name for several items together or each of them (`(이하 총칭하여
# “차주”)`, `(이하 개별적으로 또는 총칭하여 “시공사”)`) stands for no one name.
_COLLECTIVE_RE = re.compile(r"총칭|통칭|개별|합하여|통틀어")
_SHORT_RE = re.compile(r"[“\"‘'「『]([^“”\"‘’'「」『』()\n]{1,30})[”\"’'」』]")
# The end of the sentence that holds a definition: a line break, or a period,
# question or exclamation mark before a space, after neither a digit nor a
# Latin abbreviation in any letter case (`Co., Ltd. 및`, `co., ltd.`, `Sdn. Bhd.`,
# `L.P.`).
_LATIN_ABBREVIATIONS = ("co", "ltd", "inc", "corp", "pte", "pty", "sdn", "bhd", "pvt", "llc", "plc")
_SENTENCE_END_RE = re.compile(
    r"\n|(?<!\d)"
    + "".join(rf"(?<!\b(?i:{abbreviation}))" for abbreviation in _LATIN_ABBREVIATIONS)
    + r"(?<!\.[A-Za-z])[.?!](?=\s|$)"
)
# What starts a long name: list glyphs and opening marks before its first word.
_LEADING_MARKS_RE = re.compile(
    r"^[\-–—•·‧∙◦▪▫■□▶▷◆◇○●※★☆*①-⒇㉠-㉻ⓐ-ⓩ"
    r"“‘\"'「『\[<《〈]+"
)
# A word that ends with one of these closes the phrase before a long name.
_CLOSING_MARKS = frozenset(".,;:!?…·~∼)]}>”’\"'」』》〉")
# The opening mark of each closing mark a delimited long name ends with.
_OPENING_MARKS = {"”": "“", "’": "‘", "」": "「", "』": "『", '"': '"', "'": "'"}
# The closing mark of a quoted term before a name (`“시공사”란 다라마건설 주식회사`).
_QUOTE_PAIRS = {"“": "”", "‘": "’", "「": "」", "『": "』", '"': '"'}
# Particles and adnominal endings that end the word before a long name
# (`예금반환채권을 라마바은행 신탁부`, `설립된 가나다 유한회사`).
_PARTICLE_ENDINGS = frozenset("은는이가을를에의와과로도서게께한된인할될던란")
# Common nouns that end like the joining particles 와 and 과.
_NOUNS_LIKE_JOINED = frozenset({"결과", "효과", "부과", "초과", "성과", "경과", "통과", "기와"})
# A conjunction before the name joins it to another item (`원금 및 약정 이자`):
# what the short name stands for cannot be told.
_COORDINATORS = frozenset({"및", "또는", "혹은", "그리고", "겸", "등"})
# Words after which a one-word name must name an organisation (`즉 라마바은행`).
_STOP_WORDS = frozenset(
    {"각", "각각", "즉", "단", "다만", "한편", "그러나", "또한", "아울러", "따라서", "이에"}
)
# Words and endings that end a clause before a comma (`이 경우,`, `지급하고,`):
# the comma is no list comma.
_CLAUSE_WORDS = frozenset({"경우", "때", "후", "전", "시", "반면"})
_CLAUSE_ENDINGS = (
    "하고",
    "되고",
    "이고",
    "하며",
    "되며",
    "이며",
    "하면",
    "되면",
    "이면",
    "하나",
    "되나",
    "하여",
    "되어",
    "으며",
    "으나",
    "는데",
    "지만",
)
# The last word of a date before a name (`2026년 12월 10일 라마바은행`) ends
# the phrase before it, like a particle: a day after a month, or a month
# after a year. A duration or a lone year (`90일 이상 연체채권`, `3년 만기
# 회사채`, `2026년 제1회 사채`) and a dated document (`10일자 대출약정서`) are
# part of the name.
_DAY_WORD_RE = re.compile(r"\d{1,2}일")
_MONTH_WORD_RE = re.compile(r"\d{1,2}월")
_YEAR_WORD_RE = re.compile(r"(?:19|20)\d{2}년")
# Connective verb forms (`본 약정에 따라 대출금`): the noun after them is
# common, so they end the name like a particle.
_CONNECTIVES = frozenset(
    {
        "따라",
        "의하여",
        "의해",
        "위하여",
        "위해",
        "대하여",
        "대해",
        "관하여",
        "통하여",
        "통해",
        "인하여",
        "인해",
        "의거하여",
        "불구하고",
    }
)
# A word that makes the words after it part of a longer name (`…에 관한 법률`).
_INNER_ADNOMINALS = frozenset({"관한", "대한", "의한", "위한", "따른", "관련된", "관련한", "속한"})
# A first word that points at another name: a demonstrative (`그 계열회사`)
# or a relational noun (`소재 토지`, `소유 토지`).
_REFUSED_FIRST_WORDS = frozenset(
    {"그", "당해", "해당", "동", "소재", "소유", "명의", "산하", "인근", "인접"}
)
# A party's role written before its name (`위탁자 가나다개발 주식회사(이하
# “위탁자”)`): a label, not part of the name.
_ROLE_WORDS = frozenset(
    {
        "위탁자",
        "수탁자",
        "우선수익자",
        "수익자",
        "대주",
        "차주",
        "시행사",
        "시공사",
        "매도인",
        "매수인",
        "보증인",
        "연대보증인",
        "대리은행",
        "대리인",
        "임대인",
        "임차인",
        "발행인",
        "인수인",
        "주선인",
        "자산관리자",
        "업무수탁자",
        "자산보유자",
        "채권자",
        "채무자",
        "담보제공자",
        "질권설정자",
        "질권자",
        "양도인",
        "양수인",
        "신탁사",
    }
)
# A one-word name after a particle, a stop word or a connective must name an
# organisation (`(이하 “병”)는 라마바증권`); a common noun is too likely
# (`(이하 “위탁자”)는 토지`, `다음 각 호의 금액`). Common nouns that end like
# one (`수익증권`, `거래은행`) do not.
_ORGANISATION_ENDINGS = (
    "은행",
    "증권",
    "캐피탈",
    "자산운용",
    "자산신탁",
    "금융투자",
    "생명",
    "화재",
    "손해보험",
    "생명보험",
    "물산",
    "홀딩스",
    "파트너스",
    "인베스트먼트",
    "에셋",
    "금고",
    "중앙회",
    "신탁부",
    "㈜",
    "(주)",
    "(유)",
)
_ORGANISATION_LIKE_NOUNS = (
    "수익증권",
    "유가증권",
    "채무증권",
    "지분증권",
    "유동화증권",
    "어음증권",
    "담보부증권",
    "등록증권",
    "결합증권",
    "예탁증권",
    "계약증권",
    "채권은행",
    "관리은행",
    "결제은행",
    "수납은행",
    "예치은행",
    "주관은행",
    "참가은행",
    "시중은행",
    "지방은행",
    "중앙은행",
    "외국은행",
    "수탁은행",
    "거래은행",
    "지급은행",
    "개설은행",
    "매입은행",
    "통지은행",
    "보증은행",
)
# A Latin word, whose period or comma belongs to the name (`ABC Co., Ltd.`)
# when the name read so far starts with a Latin letter too.
_LATIN_WORD_RE = re.compile(r"[A-Za-z][A-Za-z.,&'-]*")
# A word of a Latin name's parenthesis (`(Singapore)`, `(Hong`, `Kong)`).
_LATIN_RUN_WORD_RE = re.compile(r"\(?[A-Za-z][A-Za-z.,&'-]*\)?")
# H1's placeholder (`○○건설`): no name yet.
_PLACEHOLDER = "○○"
# A word of a date, amount or period (`2026. 12. 10.(목)`, `금 50억원`,
# `USD 50,000,000`, `매 3개월`): a value is no name.
_CURRENCY = r"(?:USD|KRW|EUR|JPY|CNY|HKD|SGD|GBP|AUD|CHF|US\$|미화|원화|엔화|유로화|[$₩€£¥])"
_VALUE_WORD_RE = re.compile(
    r"(?:일금|금|매|연|약|총)?" + _CURRENCY + r"?[\d.,~∼]*"
    r"(?:%|원|억원|만원|천원|백만원|억|만|조|개월|년|월|일|주|bp|bps|배|달러|엔|유로|위안|파운드|"
    + _CURRENCY
    + r")?(?:\([월화수목금토일](?:요일)?\))?"
)
_LETTER_RE = re.compile(r"[A-Za-z가-힣]")
# The reading in words that follows an amount (`(금오십억원)`, `(미화 오천만달러)`).
_READING_TAIL_RE = re.compile(
    r"\((?:일금|금|미화|원화)?\s?[" + _NUMERALS + r"][" + _NUMERALS + r" ]*+"
    r"(?:원|달러|엔|유로|위안|파운드)?정?\)$"
)
# Words of a legal form alone (`주식회사`, `Pte. Ltd.`) name no one: the name
# read stopped too early (`○○○ 주식회사`, a name broken by `<br>`).
_LEGAL_FORMS = frozenset(
    {
        "주식회사",
        "유한회사",
        "유한책임회사",
        "합자회사",
        "합명회사",
        "㈜",
        "(주)",
        "(유)",
        "co.",
        "co",
        "ltd.",
        "ltd",
        "limited",
        "inc.",
        "inc",
        "corp.",
        "corp",
        "corporation",
        "company",
        "llc",
        "l.l.c.",
        "lp",
        "l.p.",
        "llp",
        "pte.",
        "pte",
        "plc",
        "gmbh",
        "ag",
        "s.a.",
        "n.v.",
        "b.v.",
    }
)
# An article or clause title before a name (`제2조(차주) 가나다물산 주식회사`).
_ARTICLE_TITLE_RE = re.compile(r"(?:제[\d○]+)?(?:조|항|호|관|장|절|편)(?:의[\d○]+)?\([^()]+\)")
_MAX_NAME_WORDS = 6
# The most characters a long name may have, spaces not counted; it bounds
# how far a reuse is read from each place.
_MAX_NAME_LENGTH = 60
# The most spaces read between two characters of a reused name.
_MAX_NAME_GAP = 3
# A reuse is followed by a particle or the copula, which may take one or two
# more endings, and then by no Hangul (`라마바은행에서도`); a compound such as
# `대출약정금액`, `라마바은행캐피탈` or `사업시행계획인가` is another word. A
# closing mark may stand between the name and the particle (`「…법률」에`).
_REUSE_TAIL_RE = re.compile(
    r"[”\"’'」』]?(?:(?:"
    + _REUSE_PARTICLES
    + r")(?:"
    + _REUSE_ENDINGS
    + r"){0,2}|"
    + _COPULA
    + r")"
    r"(?![가-힣])"
)
_NAME_BOUNDARY = r"(?<![0-9A-Za-z가-힣])"


def abbreviation_reuse(doc: DocxDocument) -> list[Finding]:
    """List a long name written again after `(이하 “X”)` defined it (review H4).

    A long name delimited by quotation marks or 「」 right before `(이하 …)`
    is the text inside them (`「자본시장과 금융투자업에 관한 법률」`). Otherwise
    it is the words right before `(이하 …)`, back to the start of the line, a
    closing mark, an article title (`제2조(차주)`, `제○○조(대주)`), a quoted term
    (`“시공사”란`), a list glyph or the word before them that ends with a
    particle or is a connective (`따라`), the last word of a date (`12월
    10일`; a duration such as `90일` and a dated document's `10일자` belong
    to the name), a word such as `즉` or `다만`, or a clause comma (`이 경우,`,
    `지급하고,`); a Latin word
    or words in parentheses belong to a Latin name (`Holdings (Hong Kong)
    Limited`), as do the period and comma of `ABC Co., Ltd.`. Right after
    another definition only a joining word (`와`, `과`, `및`, `또는`, a comma)
    starts a name for certain; after any other particle (`(이하 “위탁자”)는`)
    the name reads as after a particle, and without one (`(이하 “X”) 소유
    토지`) none is read. A one-word name after a particle, stop word,
    connective, date or clause comma must name an organisation (it ends in
    `은행`, `증권`, `캐피탈`, …, and is no common noun such as `수익증권` or
    `자금관리은행`):
    `다음 각 호의 금액` is no name. No name is read when a conjunction stands
    before it (except right after a definition), a word such as `관한`, a
    quoted phrase (`“가나다 타워” 신축사업`), or a word ending in `와`/`과` or a
    list comma; when it has more than six words or 60 characters, holds
    `이하`, H1's `○○` or an unclosed parenthesis, starts with a demonstrative
    or relational noun (`그`, `소재`, `소유`), is only a legal form
    (`주식회사`, `Pte. Ltd.`) or is a date, amount or period
    (`2026. 12. 10.(목)`, `금 1억 2천5백만원`, `USD 50,000,000`, also with
    its reading); nor for a short name of several items together
    (`총칭하여`). A party's role before the name is a label, not part of it
    (`위탁자 가나다개발 주식회사`, `위탁자 겸 수익자 가나다개발 주식회사`),
    unless one word that names no organisation follows (`시행사 대표이사`). A
    reuse is the long name after the sentence that defines it (a period after
    a Latin abbreviation such as `Ltd.` or `ltd.` ends none), not inside
    a longer word, with up to three spaces or none between any two of its
    characters, followed directly by a particle or the copula (it is used in
    a sentence). A name alone in a cell, a party list or `예금주: …` is not
    followed by one and is not listed: a legal document writes it whole there
    on purpose; nor is a compound (`대출약정금액`, `사업시행계획인가`). A short
    name that holds its long name, or equals it with or without spaces, is
    not a short name. Main body only, read as Word shows it without footnote
    marks, pictures and zero-width characters (`가나다물산 주식회사[^1](이하
    “회사”)`). Time is linear in the text: the names are read through one tree
    of their characters, and each place a bounded length.

    Args:
        doc: Open document to read without modifying it.

    Returns:
        One entry per reuse in reading order: the long name, the short name
        its first definition gave it, the last heading before the reuse (or
        None) and up to 30 characters of text on each side.
    """
    paragraphs = _plain_paragraphs(doc)
    defined = _definitions(paragraphs)
    found: list[Finding] = []
    if not defined:
        return found
    # The names without spaces, one character per level; "" marks a name's end.
    tree: dict[str, Any] = {}
    for name in defined:
        node = tree
        for character in "".join(name.split()):
            node = node.setdefault(character, {})
        node[""] = name
    first_characters = re.escape("".join(sorted(tree)))
    candidates = re.compile(_NAME_BOUNDARY + "[" + first_characters + "]")
    first_paragraph = min(defined_in for _, defined_in, _ in defined.values())
    for index in range(first_paragraph, len(paragraphs)):
        text, code, heading = paragraphs[index]
        hits: list[tuple[int, int, str]] = []
        reached: dict[str, int] = {}
        for candidate in candidates.finditer(text):
            position = candidate.start()
            for end, name in _names_at(tree, text, position):
                _, defined_in, start = defined[name]
                if index < defined_in or (index == defined_in and position < start):
                    continue
                if reached.get(name, 0) > position:
                    continue
                if _REUSE_TAIL_RE.match(text, end) is None:
                    continue
                reached[name] = end
                if not _touches_code(code, position, end):
                    hits.append((position, end, name))
        for start, end, name in sorted(hits):
            found.append(
                {
                    "name": name,
                    "short": defined[name][0],
                    "heading": heading,
                    "context": _context(text, start, end),
                }
            )
    return found


def _names_at(tree: dict[str, Any], text: str, position: int) -> list[tuple[int, str]]:
    """The defined names that `text` spells from `position`, spaces ignored.

    At most `_MAX_NAME_GAP` spaces are read between two characters, and no
    name is longer than `_MAX_NAME_LENGTH`, so each place is read a bounded
    length.

    Args:
        tree: The names without spaces, one character per level.
        text: A paragraph's text.
        position: Where a name may start.

    Returns:
        Each name's end in `text` and the name, shortest first.
    """
    found: list[tuple[int, str]] = []
    node: dict[str, Any] | None = tree
    cursor = position
    gap = 0
    while node is not None and cursor < len(text):
        character = text[cursor]
        cursor += 1
        if character.isspace():
            gap += 1
            if gap > _MAX_NAME_GAP:
                break
            continue
        gap = 0
        node = node.get(character)
        if node is None:
            break
        name = node.get("")
        if name is not None:
            found.append((cursor, name))
    return found


def _definitions(
    paragraphs: list[tuple[str, list[bool], str | None]],
) -> dict[str, tuple[str, int, int]]:
    """Each long name's first definition.

    Args:
        paragraphs: The main body's shown paragraphs (`_plain_paragraphs`).

    Returns:
        The long name, by its first definition, mapped to its short name, the
        index of the defining paragraph and the offset where reuses may start
        there (after the defining sentence). Names that differ only in spaces
        are one name.
    """
    defined: dict[str, tuple[str, int, int]] = {}
    seen: set[str] = set()
    for index, (text, code, _) in enumerate(paragraphs):
        floor = 0
        ends: list[int] | None = None
        for match in _DEFINITION_RE.finditer(text):
            previous, floor = floor, match.end()
            if _touches_code(code, *match.span()):
                continue
            if len((match["before"] or "").rstrip().rstrip(",")) > _MAX_LEAD:
                continue
            if _COLLECTIVE_RE.search((match["lead"] or "") + (match["verb"] or "")):
                continue
            shorts = _SHORT_RE.findall(match["shorts"])
            name = _long_name(text, match.start(), previous)
            if name is None:
                continue
            key = "".join(name.split())
            if key in seen or any(key in "".join(short.split()) for short in shorts):
                continue
            seen.add(key)
            if ends is None:
                ends = [end.start() for end in _SENTENCE_END_RE.finditer(text)]
            after = bisect.bisect_left(ends, match.end())
            defined[name] = (shorts[0], index, ends[after] + 1 if after < len(ends) else len(text))
    return defined


def _long_name(text: str, start: int, floor: int) -> str | None:
    """The long name that ends right before `text[start]`, or None when it cannot be told.

    Only the text after the previous definition is read, so a paragraph of
    many definitions is read once.

    Args:
        text: The paragraph's text.
        start: Where the definition's `(` stands.
        floor: Where the text after the previous definition starts (0 for none).

    Returns:
        The name's words joined by single spaces, or None.
    """
    line_start = max(text.rfind("\n", floor, start), text.rfind("\t", floor, start)) + 1
    begin = max(floor, line_start)
    segment = text[begin:start].rstrip()
    if not segment:
        return None
    if segment[-1] in _OPENING_MARKS:
        return _marked_name(segment)
    words = segment.split()
    # The first word after another definition joins the two when it is a
    # joining word (`(이하 “갑”)와 라마바은행(이하 “을”)`): a hard start.
    after_definition = floor > 0 and begin == floor
    name: list[str] = []  # from the last word back
    hard_stop = True
    index = len(words) - 1
    while index >= 0:
        word = words[index]
        if index < len(words) - 1:
            if word in _ROLE_WORDS and (len(name) > 1 or _names_organisation(name[0])):
                # A party's role before its name (`위탁자 겸 수익자 가나다개발
                # 주식회사`) starts it; `시행사 대표이사` is the role's officer,
                # a name of two words.
                break
            stop = _stop_before(words, index, after_definition and index == 0, name)
            if stop is None:
                return None
            if stop == "latin":
                opening = _latin_parenthesis(words, index)
                if opening is None:
                    break
                name.extend(reversed(words[opening : index + 1]))
                if len(name) > _MAX_NAME_WORDS:
                    return None
                index = opening - 1
                continue
            if stop != "word":
                hard_stop = stop == "hard"
                break
        if _PLACEHOLDER in word:
            # H1's placeholder in a word of the name (`○○건설`, whose `○` the
            # list glyphs would strip): no name yet.
            return None
        stripped = _LEADING_MARKS_RE.sub("", word)
        if stripped.startswith("(") and stripped.count("(") > stripped.count(")"):
            stripped = stripped.lstrip("(")
        if stripped:
            name.append(stripped)
            if len(name) > _MAX_NAME_WORDS:
                return None
        if stripped != word:
            break
        index -= 1
    else:
        # Right after another definition with no joining word between
        # (`(이하 “X”) 소유 토지`), the words continue that definition.
        if after_definition:
            return None
    if not name:
        return None
    name.reverse()
    if len(name) == 1 and not hard_stop and not _names_organisation(name[0]):
        return None
    return _checked_name(" ".join(name))


def _stop_before(words: list[str], index: int, first_after: bool, name: list[str]) -> str | None:
    """What the word before the name read so far does.

    Args:
        words: The words before the definition.
        index: The word to judge; the name read so far follows it.
        first_after: Whether it is the first word after another definition.
        name: The name's words read so far, from the last back.

    Returns:
        `word` when it belongs to the name, `latin` when it closes a Latin
        parenthesis of the name, `hard` when the name starts after it for
        certain, `soft` when a one-word name must name an organisation, or
        None when no name can be told.
    """
    word = words[index]
    if word in _INNER_ADNOMINALS:
        return None
    if all(part in _COORDINATORS for part in word.split("/")):
        return "hard" if first_after else None
    if word[-1] in _OPENING_MARKS:
        # A quoted phrase right before the words (`“가나다 타워” 신축사업`)
        # makes them part of a longer name.
        return None
    closer = _QUOTE_PAIRS.get(word[0])
    if closer is not None and closer in word[1:]:
        return "hard"
    if word in _CONNECTIVES or _ends_date(words, index):
        return "soft"
    if word in _STOP_WORDS or word[-1] in _PARTICLE_ENDINGS:
        joined = word[-1] in "와과" and word not in _NOUNS_LIKE_JOINED
        if joined and not first_after:
            return None
        return "hard" if first_after and joined else "soft"
    if _ARTICLE_TITLE_RE.fullmatch(word):
        return "hard"
    if word[-1] not in _CLOSING_MARKS or _balanced_tail(word):
        return "word"
    if _LATIN_WORD_RE.match(name[-1]):
        if _LATIN_WORD_RE.fullmatch(word):
            return "word"
        if word.endswith(")"):
            return "latin"
    if word.endswith(",") and not first_after:
        # A list comma joins the name to another item; after a clause comma
        # a one-word name must name an organisation, as after a particle.
        return "soft" if _ends_clause(word.rstrip(",")) else None
    return "hard"


def _ends_date(words: list[str], index: int) -> bool:
    """Whether `words[index]` is the last word of a date: a day after its
    month (`12월 10일`), or a month after its year and before no day of its
    own (`2026년 12월`; not the `12월` of `2026년 12월 10일자`)."""
    if index == 0:
        return False
    word, before = words[index], words[index - 1]
    if _DAY_WORD_RE.fullmatch(word):
        return _MONTH_WORD_RE.fullmatch(before) is not None
    return (
        _MONTH_WORD_RE.fullmatch(word) is not None
        and _YEAR_WORD_RE.fullmatch(before) is not None
        and _DAY_WORD_RE.match(words[index + 1]) is None
    )


def _ends_clause(word: str) -> bool:
    """Whether a word before a comma ends a clause (`이에,`, `이 경우,`,
    `지급하고,`), not a list item."""
    return (
        word in _STOP_WORDS
        or word in _CONNECTIVES
        or word in _CLAUSE_WORDS
        or word.endswith(_CLAUSE_ENDINGS)
        or (word != "" and word[-1] in _PARTICLE_ENDINGS)
    )


def _latin_parenthesis(words: list[str], index: int) -> int | None:
    """Where the Latin parenthesis that `words[index]` closes opens (`(Hong Kong)`).

    Returns:
        The index of the word that opens it, when every word from there is
        Latin and it opens within six words; else None.
    """
    for opening in range(index, max(-1, index - _MAX_NAME_WORDS), -1):
        if words[opening].startswith("("):
            run = words[opening : index + 1]
            return opening if all(_LATIN_RUN_WORD_RE.fullmatch(word) for word in run) else None
    return None


def _names_organisation(word: str) -> bool:
    """Whether one word names an organisation (`라마바증권`, `가나다물산㈜`)."""
    if word in _ROLE_WORDS or word.endswith(_ORGANISATION_LIKE_NOUNS):
        return False
    return any(len(word) > len(end) and word.endswith(end) for end in _ORGANISATION_ENDINGS)


def _marked_name(segment: str) -> str | None:
    """The name inside the quotation marks or 「」 that end `segment`, or None.

    The author delimited it, so it is read whole whatever it holds
    (`「자본시장과 금융투자업에 관한 법률 시행령」`); a closing mark without its
    opening mark gives no name.
    """
    opening = segment.rfind(_OPENING_MARKS[segment[-1]], 0, len(segment) - 1)
    if opening < 0:
        return None
    inner = segment[opening + 1 : -1]
    if any(mark in inner for mark in "“”\"‘’'「」『』"):
        return None
    return _checked_name(" ".join(inner.split()))


def _checked_name(name: str) -> str | None:
    """The name, or None for one too short or too long, holding `이하`, `○○`
    or an unclosed parenthesis, starting with a demonstrative or relational
    noun, only a legal form or a value (with its reading: `금5,000원(금오천원)`)."""
    if (
        len(name) < 2
        or len("".join(name.split())) > _MAX_NAME_LENGTH
        or "이하" in name
        or _PLACEHOLDER in name
        or name.count("(") != name.count(")")
        or not _LETTER_RE.search(name)
    ):
        return None
    amount = _AMOUNT_RE.match(name)
    if amount is not None and name[amount.end() :].strip() in ("", "정"):
        # An amount as H3 reads it (`금 1억 2천5백만원`, `금 50억원정`).
        return None
    words = name.split()
    if words[0] in _REFUSED_FIRST_WORDS:
        return None
    if all(word.lower().rstrip(",") in _LEGAL_FORMS for word in words):
        return None
    value = _READING_TAIL_RE.sub("", name).split()
    if (
        value
        and any(character.isdigit() for character in name)
        and all(_VALUE_WORD_RE.fullmatch(word) for word in value)
    ):
        return None
    return name


def _balanced_tail(word: str) -> bool:
    """Whether a word ends with a parenthesis it opens itself (`가나다제일차(유)`)."""
    return word.endswith(")") and not word.startswith("(") and word.count("(") == word.count(")")


# ═══════════════════════════════════════════════════════════════════════════════
# CHANGES BETWEEN TWO RENDERS AND LOCKED WORDING (H6)
# ═══════════════════════════════════════════════════════════════════════════════

# Rounds of matching inside the stretches still unmatched; each round reads
# every paragraph at most once, so the comparison stays near linear.
_MATCH_ROUNDS = 8
# A locked paragraph shorter than this, whitespace aside, would be found in
# almost any document and is not checked.
_LOCKED_MIN_CHARS = 8
_LOCKED_MAX_PARAGRAPHS = 2000
# Paragraphs tried as the nearest one to a locked paragraph that is missing.
_NEAREST_CANDIDATES = 20

ShownParts = dict[str, list[tuple[str, str | None]]]


def _shown_parts(doc: DocxDocument) -> ShownParts:
    """Every part's shown paragraphs, in the order a reader meets them.

    The text is read as the other checks read it (`_visible_paragraphs`: no
    field instructions, table-of-contents results, hidden or deleted text),
    inline code and code panels included, without note marks, pictures (U+FFFC) and the characters
    Word shows as nothing, and without spaces at its ends. Empty paragraphs
    are left out. Header and footer paragraphs are listed once for the same
    text, however many sections repeat them.

    Args:
        doc: Open document to read without modifying it.

    Returns:
        Part label (`body`, `footnotes`, `endnotes`, `header`, `footer`) to
        its paragraphs: the text and, in the body, the last heading up to it.
    """
    code_font = _code_font(doc)
    shown: ShownParts = {"body": []}
    for text, _, heading in _body_paragraphs(doc, code_font, read_panels=True):
        text = _plain_text(text)
        if text:
            shown["body"].append((text, heading))
    parts = sorted(
        (
            (list(_MARKER_PARTS).index(part.content_type), str(part.partname), part)
            for part in doc.part.package.parts
            if part.content_type in _MARKER_PARTS
        ),
        key=lambda item: (item[0], item[1]),
    )
    repeated: set[tuple[str, str]] = set()
    for _, _, part in parts:
        root = getattr(part, "element", None)
        if root is None:
            root = _parse_xml_part(part.blob)
            if root is None:
                continue
        label = _MARKER_PARTS[part.content_type]
        paragraphs = shown.setdefault(label, [])
        for _, text, _ in _visible_paragraphs(root, code_font, read_panels=True):
            text = _plain_text(text)
            if not text:
                continue
            if label in ("header", "footer"):
                if (label, text) in repeated:
                    continue
                repeated.add((label, text))
            paragraphs.append((text, None))
    return shown


def _plain_text(text: str) -> str:
    """Shown text without object marks and zero-width characters, ends trimmed."""
    if _OBJECT in text or not _ZERO_WIDTH.isdisjoint(text):
        text = "".join(
            character for character in text if character != _OBJECT and character not in _ZERO_WIDTH
        )
    return text.strip()


def text_changes(previous: DocxDocument, current: DocxDocument) -> list[dict[str, Any]]:
    """List where the shown text of two documents differs (review H6).

    A request to revise part of a document is checked against this list: what
    is not listed reads the same in both. Only text is compared, paragraph by
    paragraph and part by part (`_shown_parts`); a change of formatting, a
    moved page break or a picture is not listed. Paragraphs equal in both
    documents are matched first on those that occur once in each
    (`_differences`), so a paragraph moved elsewhere is listed as removed in
    one place and added in the other.

    Args:
        previous: The earlier document, read without modifying it.
        current: The later document, read without modifying it.

    Returns:
        One entry per stretch that differs, in the order of the later
        document within each part: `kind` (`changed`, `added` or `removed`),
        `part`, `heading` (the last body heading up to the stretch, in the
        later document, or in the earlier one for a removal), `before` and
        `after` (the paragraphs of each document). Where one paragraph
        replaces one, `changed_from` and `changed_to` hold the text between
        the start and the end the two share.
    """
    old_parts, new_parts = _shown_parts(previous), _shown_parts(current)
    found: list[dict[str, Any]] = []
    for label in ("body", *_MARKER_PARTS.values()):
        old, new = old_parts.get(label, []), new_parts.get(label, [])
        old_texts = [text for text, _ in old]
        new_texts = [text for text, _ in new]
        for old_start, old_end, new_start, new_end in _differences(old_texts, new_texts):
            before, after = old_texts[old_start:old_end], new_texts[new_start:new_end]
            if after:
                heading = new[new_start][1]
            else:
                heading = old[old_start][1]
            change: dict[str, Any] = {
                "kind": "changed" if before and after else ("added" if after else "removed"),
                "part": label,
                "heading": heading,
                "before": before,
                "after": after,
            }
            if len(before) == 1 and len(after) == 1:
                change["changed_from"], change["changed_to"] = _differing_middle(
                    before[0], after[0]
                )
            found.append(change)
    return found


def _differences(old: Sequence[str], new: Sequence[str]) -> list[tuple[int, int, int, int]]:
    """The stretches where two lists of paragraphs differ.

    Equal starts and ends are set aside; of the rest, the paragraphs that
    occur exactly once in each list and stand in the same order are matched
    (`_anchors`), and each stretch between two matches is read the same way,
    at most `_MATCH_ROUNDS` times. A stretch left with no such paragraph is
    one difference. Every round reads each paragraph at most once.

    Args:
        old: The earlier paragraphs.
        new: The later paragraphs.

    Returns:
        `(old start, old end, new start, new end)` of each difference, in
        order; one of the two ranges may be empty.
    """
    found: list[tuple[int, int, int, int]] = []
    pending = [(0, len(old), 0, len(new), 0)]
    while pending:
        old_start, old_end, new_start, new_end, depth = pending.pop()
        while old_start < old_end and new_start < new_end and old[old_start] == new[new_start]:
            old_start += 1
            new_start += 1
        while old_start < old_end and new_start < new_end and old[old_end - 1] == new[new_end - 1]:
            old_end -= 1
            new_end -= 1
        if old_start == old_end and new_start == new_end:
            continue
        anchors: list[tuple[int, int]] = []
        if old_start < old_end and new_start < new_end and depth < _MATCH_ROUNDS:
            anchors = _anchors(old, old_start, old_end, new, new_start, new_end)
        if not anchors:
            found.append((old_start, old_end, new_start, new_end))
            continue
        for old_index, new_index in anchors:
            pending.append((old_start, old_index, new_start, new_index, depth + 1))
            old_start, new_start = old_index + 1, new_index + 1
        pending.append((old_start, old_end, new_start, new_end, depth + 1))
    return sorted(found, key=lambda item: (item[2], item[0]))


def _anchors(
    old: Sequence[str],
    old_start: int,
    old_end: int,
    new: Sequence[str],
    new_start: int,
    new_end: int,
) -> list[tuple[int, int]]:
    """Paragraphs that occur once in each range, kept in the longest common order.

    Returns:
        `(old index, new index)` pairs, rising in both.
    """
    old_count = Counter(old[index] for index in range(old_start, old_end))
    new_place: dict[str, int] = {}
    new_count: Counter[str] = Counter()
    for index in range(new_start, new_end):
        new_count[new[index]] += 1
        new_place[new[index]] = index
    pairs = [
        (index, new_place[old[index]])
        for index in range(old_start, old_end)
        if old_count[old[index]] == 1 and new_count.get(old[index]) == 1
    ]
    # The longest run of pairs whose new index rises (patience sorting).
    tails: list[int] = []
    tail_pairs: list[int] = []
    back: list[int] = []
    for number, (_, new_index) in enumerate(pairs):
        place = bisect.bisect_left(tails, new_index)
        if place == len(tails):
            tails.append(new_index)
            tail_pairs.append(number)
        else:
            tails[place] = new_index
            tail_pairs[place] = number
        back.append(tail_pairs[place - 1] if place else -1)
    chain: list[tuple[int, int]] = []
    number = tail_pairs[-1] if tail_pairs else -1
    while number != -1:
        chain.append(pairs[number])
        number = back[number]
    chain.reverse()
    return chain


def _differing_middle(before: str, after: str) -> tuple[str, str]:
    """What is left of two texts without the start and the end they share."""
    limit = min(len(before), len(after))
    start = 0
    while start < limit and before[start] == after[start]:
        start += 1
    end = 0
    while end < limit - start and before[len(before) - 1 - end] == after[len(after) - 1 - end]:
        end += 1
    return before[start : len(before) - end], after[start : len(after) - end]


def locked_text(doc: DocxDocument, wording: str) -> tuple[list[dict[str, Any]], int]:
    """List the locked paragraphs a document does not show (review H6).

    `wording` holds one paragraph a line, as Word shows it (plain text, no
    Markdown); blank lines separate nothing and are skipped. A paragraph is
    present when one shown paragraph of the document holds it, whitespace
    aside (a line break, a tab, an ordinary or no-break space), so a clause
    wrapped differently in the two files still matches. Characters are
    compared as shown: no folding of case, digits or marks.

    Args:
        doc: Open document to read without modifying it.
        wording: The locked paragraphs, one a line.

    Returns:
        The findings and the number of paragraphs checked. A finding has
        `kind` (`missing`, or `too_short` for a paragraph of fewer than
        `_LOCKED_MIN_CHARS` characters, which is not checked), `line` (its
        one-based line in `wording`) and `text`. A missing paragraph has
        `nearest`: the shown paragraph that shares the longest start and end
        with it (part, heading and text), with `locked_part` and `shown_part`,
        what the two do not share; or None when no paragraph starts or ends
        as it does.

    Raises:
        ValueError: `wording` holds more than `_LOCKED_MAX_PARAGRAPHS`
            paragraphs.
    """
    lines = [
        (number, line.strip())
        for number, line in enumerate(wording.lstrip("\ufeff").splitlines(), 1)
        if line.strip()
    ]
    if len(lines) > _LOCKED_MAX_PARAGRAPHS:
        raise ValueError(
            f"The locked text holds {len(lines):,} paragraphs; "
            f"at most {_LOCKED_MAX_PARAGRAPHS:,} are checked"
        )
    shown: list[tuple[str, str, str | None, str]] = []
    for label, paragraphs in _shown_parts(doc).items():
        for text, heading in paragraphs:
            shown.append((_squeezed(text), label, heading, text))
    whole = {squeezed for squeezed, _, _, _ in shown}
    # A line break cannot be in a squeezed paragraph: no match runs across two.
    joined = "\n".join(squeezed for squeezed, _, _, _ in shown)
    starts: dict[str, list[int]] = {}
    ends: dict[str, list[int]] = {}
    for index, (squeezed, _, _, _) in enumerate(shown):
        if len(squeezed) >= _LOCKED_MIN_CHARS:
            for keys, key in (
                (starts, squeezed[:_LOCKED_MIN_CHARS]),
                (ends, squeezed[-_LOCKED_MIN_CHARS:]),
            ):
                places = keys.setdefault(key, [])
                if len(places) < _NEAREST_CANDIDATES:
                    places.append(index)
    found: list[dict[str, Any]] = []
    checked = 0
    for number, line in lines:
        locked = _squeezed(_plain_text(line))
        if len(locked) < _LOCKED_MIN_CHARS:
            found.append({"kind": "too_short", "line": number, "text": line})
            continue
        checked += 1
        if locked in whole or locked in joined:
            continue
        finding: dict[str, Any] = {"kind": "missing", "line": number, "text": line, "nearest": None}
        candidates = [
            *starts.get(locked[:_LOCKED_MIN_CHARS], []),
            *ends.get(locked[-_LOCKED_MIN_CHARS:], []),
        ]
        best: tuple[int, int] | None = None
        for index in candidates:
            locked_part, shown_part = _differing_middle(locked, shown[index][0])
            shared = len(locked) - len(locked_part)
            if best is None or shared > best[0]:
                best = (shared, index)
                finding["locked_part"], finding["shown_part"] = locked_part, shown_part
        if best is not None:
            _, label, heading, text = shown[best[1]]
            finding["nearest"] = {"part": label, "heading": heading, "text": text}
        found.append(finding)
    return found, checked


def _squeezed(text: str) -> str:
    """A text without its whitespace, decomposed Hangul composed as Word draws it."""
    text = "".join(text.split())
    if _JAMO_RE.search(text):
        text = _JAMO_RE.sub(lambda jamo: unicodedata.normalize("NFC", jamo.group()), text)
    return text


# ═══════════════════════════════════════════════════════════════════════════════
# DECLARED TERM GROUPS AND REQUIRED ITEMS (H12, H13)
# ═══════════════════════════════════════════════════════════════════════════════

_MAX_GROUPS = 200
_MAX_VARIANTS = 20
_MAX_EXPRESSION_CHARS = 60
_MAX_REQUIRED = 500
_SPACES_RE = re.compile(r"\s+")


def _wording_paragraphs(doc: DocxDocument) -> list[tuple[str, str | None, str, Any, str]]:
    """Every part's shown paragraphs as the wording checks read them.

    Like `_shown_parts`, but code is not wording: code panels are not read and
    each character of inline code is an object mark (U+FFFC), as a note mark
    or picture is, so that no expression is found in or across code. Runs of
    whitespace are one space. A paragraph that shows no character is left
    out, and a header or footer paragraph is listed once for the same text.

    A registration number partly in inline code leaves a piece of itself in
    that text, with no shape to recognise. Each paragraph therefore comes
    with the text to quote from: the same text, character for character,
    with the digits masked that `identifier_shapes` masks in the paragraph
    as shown, code included.

    Args:
        doc: Open document to read without modifying it.

    Returns:
        Per paragraph, in the order a reader meets them: its part (`body`,
        `footnotes`, `endnotes`, `header`, `footer`), the last body heading
        up to it (None outside the body), its text, its element and the text
        to quote from.
    """
    code_font = _code_font(doc)

    def wording(text: str, code: list[bool]) -> str:
        if any(code):
            text = "".join(
                _OBJECT if is_code else character
                for character, is_code in zip(text, code, strict=True)
            )
        if not _ZERO_WIDTH.isdisjoint(text):
            text = "".join(character for character in text if character not in _ZERO_WIDTH)
        return _SPACES_RE.sub(" ", text).strip()

    def quotable(shown: str, text: str, code: list[bool]) -> str:
        # A mask changes digits alone, so both texts are reworded alike.
        masked = _listed_masked(text)
        return shown if masked == text else wording(masked, code)

    styles = _StyleLookup(doc)
    found: list[tuple[str, str | None, str, Any, str]] = []
    heading: str | None = None
    for paragraph, text, code in _visible_paragraphs(doc.element.body, code_font):
        style = styles.paragraph_style(Paragraph(paragraph, doc))
        if style is not None and style.name.startswith("Heading "):
            heading = " ".join(text.replace(_OBJECT, "").split()) or heading
        shown = wording(text, code)
        if shown.replace(_OBJECT, "").strip():
            found.append(("body", heading, shown, paragraph, quotable(shown, text, code)))
    parts = sorted(
        (
            (list(_MARKER_PARTS).index(part.content_type), str(part.partname), part)
            for part in doc.part.package.parts
            if part.content_type in _MARKER_PARTS
        ),
        key=lambda item: (item[0], item[1]),
    )
    repeated: set[tuple[str, str]] = set()
    for _, _, part in parts:
        root = getattr(part, "element", None)
        if root is None:
            root = _parse_xml_part(part.blob)
            if root is None:
                continue
        label = _MARKER_PARTS[part.content_type]
        for paragraph, text, code in _visible_paragraphs(root, code_font):
            shown = wording(text, code)
            if not shown.replace(_OBJECT, "").strip():
                continue
            if label in ("header", "footer"):
                if (label, shown) in repeated:
                    continue
                repeated.add((label, shown))
            found.append((label, None, shown, paragraph, quotable(shown, text, code)))
    return found


def _expressions(value: Any, what: str, least: int) -> list[str]:
    """A declared list of expressions, checked and with single spaces.

    Raises:
        ValueError: The value is not a list of `least` to `_MAX_VARIANTS`
            different, non-empty strings of at most `_MAX_EXPRESSION_CHARS`
            characters.
    """
    if not isinstance(value, list) or not all(isinstance(item, str) for item in value):
        raise ValueError(f"{what} must be a list of strings")
    expressions = [_SPACES_RE.sub(" ", item).strip() for item in value]
    if not least <= len(expressions) <= _MAX_VARIANTS:
        raise ValueError(f"{what} must hold {least} to {_MAX_VARIANTS} expressions")
    if len(set(expressions)) != len(expressions):
        raise ValueError(f"{what} holds an expression twice")
    for expression in expressions:
        if not expression or len(expression) > _MAX_EXPRESSION_CHARS or _OBJECT in expression:
            raise ValueError(
                f"{what} holds an empty expression or one over {_MAX_EXPRESSION_CHARS} characters"
            )
    return expressions


def term_variants(doc: DocxDocument, groups: Any) -> tuple[list[dict[str, Any]], int]:
    """List the declared term groups of which a document shows several (review H12).

    A group names expressions an author has decided are one thing
    (`{"대출약정": ["대출약정", "대출 약정", "여신약정"]}`); a group whose
    expressions the author means to tell apart is not declared. Only declared
    groups are read. An expression is found wherever its characters are
    shown, also inside a longer word, runs of whitespace as one space, code
    aside; where two expressions of a group start at one place the longer is
    read (`대출약정서` is not also `대출약정`), and what is read once is not
    read again.

    Args:
        doc: Open document to read without modifying it.
        groups: The declared groups: a mapping of a group's name to its
            expressions.

    Returns:
        One finding per group with two or more expressions shown, in the
        order declared, and the number of groups read. A finding has `group`
        and `used`: per expression shown, its `text`, `count` and the `part`,
        `heading` and `context` of its first place, in the order declared.

    Raises:
        ValueError: `groups` is not a mapping of names to 2 to
            `_MAX_VARIANTS` different expressions, or holds more than
            `_MAX_GROUPS`.
    """
    if not isinstance(groups, dict) or not all(isinstance(name, str) for name in groups):
        raise ValueError("term_groups must be an object of group names")
    if len(groups) > _MAX_GROUPS:
        raise ValueError(f"term_groups holds more than {_MAX_GROUPS} groups")
    declared = {
        name: _expressions(value, f"term_groups[{name!r}]", 2) for name, value in groups.items()
    }
    paragraphs = [
        (label, heading, text, quotable)
        for label, heading, text, _, quotable in _wording_paragraphs(doc)
    ]
    found: list[dict[str, Any]] = []
    for name, expressions in declared.items():
        # Longest first: Python tries alternatives in order at each place.
        pattern = re.compile(
            "|".join(re.escape(item) for item in sorted(expressions, key=len, reverse=True))
        )
        used: dict[str, dict[str, Any]] = {}
        for label, heading, text, quotable in paragraphs:
            for match in pattern.finditer(text):
                entry = used.get(match.group())
                if entry is None:
                    used[match.group()] = {
                        "text": match.group(),
                        "count": 1,
                        "part": label,
                        "heading": heading,
                        "context": _context(quotable, match.start(), match.end()),
                    }
                else:
                    entry["count"] += 1
        if len(used) > 1:
            found.append(
                {"group": name, "used": [used[item] for item in expressions if item in used]}
            )
    return found, len(declared)


def required_items(doc: DocxDocument, required: Any) -> tuple[list[dict[str, Any]], int]:
    """List the declared items a document does not show (review H13).

    An item is an expression, or a name with the expressions any one of
    which will do (`{"name": "기한이익 상실", "any": ["기한이익 상실",
    "기한의 이익 상실"]}`). It is present when one shown paragraph holds one
    of its expressions, whitespace aside, code aside. That the words are
    shown says nothing of whether the clause is right or complete.

    Args:
        doc: Open document to read without modifying it.
        required: The declared items.

    Returns:
        One finding per item not shown (`name` and the expressions looked
        for, `any`), in the order declared, and the number of items read.

    Raises:
        ValueError: `required` is not a list of at most `_MAX_REQUIRED`
            expressions or name-and-expressions objects.
    """
    if not isinstance(required, list):
        raise ValueError("required must be a list")
    if len(required) > _MAX_REQUIRED:
        raise ValueError(f"required holds more than {_MAX_REQUIRED} items")
    items: list[tuple[str, list[str]]] = []
    for number, item in enumerate(required, 1):
        what = f"required[{number}]"
        if isinstance(item, str):
            items.append((item.strip(), _expressions([item], what, 1)))
        elif (
            isinstance(item, dict)
            and set(item) == {"name", "any"}
            and isinstance(item["name"], str)
            and item["name"].strip()
        ):
            items.append((item["name"].strip(), _expressions(item["any"], what + ".any", 1)))
        else:
            raise ValueError(f"{what} must be an expression or an object with name and any")
    # A line break cannot be in a squeezed paragraph: no match runs across two.
    joined = "\n".join(_squeezed(text) for _, _, text, _, _ in _wording_paragraphs(doc))
    found = [
        {"name": name, "any": expressions}
        for name, expressions in items
        if not any(_squeezed(expression) in joined for expression in expressions)
    ]
    return found, len(items)


# ═══════════════════════════════════════════════════════════════════════════════
# FONTS (H15)
# ═══════════════════════════════════════════════════════════════════════════════

_FONT_ATTRIBUTES = ("ascii", "hAnsi", "eastAsia", "cs")
_THEME_ATTRIBUTES = ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme")
_THEME_SCRIPTS = {"HAnsi": "latin", "Ascii": "latin", "EastAsia": "ea", "Bidi": "cs"}
_DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_THEME_TYPE = "application/vnd.openxmlformats-officedocument.theme+xml"
# Parts whose runs a reader sees, and parts that only define formatting.
_FONT_RUN_PARTS = frozenset({CT.WML_DOCUMENT_MAIN, *_MARKER_PARTS})
_FONT_DEFINITION_PARTS = frozenset({CT.WML_STYLES, CT.WML_NUMBERING})


def fonts_used(doc: DocxDocument) -> list[dict[str, Any]]:
    """List the fonts a document names (review H15).

    A computer that does not have a font draws another in its place, which
    moves line and page breaks. The list says which fonts the recipient
    needs; it does not know which the recipient has. Every `w:rFonts` of the
    main document, notes, headers and footers is read, with those of the
    document defaults, of the styles in use (a style a paragraph, run or
    table of those parts names, a default style, and the styles they are
    based on or linked to) and of the numbering levels, for Latin, East
    Asian and complex-script text alike. A theme font
    (`w:asciiTheme="minorHAnsi"`) is read as the name the theme gives it,
    and left out when the theme gives none.

    Args:
        doc: Open document to read without modifying it.

    Returns:
        One entry per font name, most used first: `name`, `runs` (runs of
        the shown parts that name it themselves) and `definitions` (document
        defaults, styles in use and numbering levels that name it).
    """
    theme: dict[str, str] = {}
    shown: list[Any] = []
    defining: list[Any] = []
    for part in sorted(doc.part.package.parts, key=lambda part: str(part.partname)):
        kind = part.content_type
        if kind != _THEME_TYPE and kind not in _FONT_RUN_PARTS | _FONT_DEFINITION_PARTS:
            continue
        root = getattr(part, "element", None)
        if root is None:
            root = _parse_xml_part(part.blob)
            if root is None:
                continue
        if kind == _THEME_TYPE:
            for weight in ("major", "minor"):
                fonts = next(root.iter(f"{_DRAWING}{weight}Font"), None)
                if fonts is not None:
                    for script in ("latin", "ea", "cs"):
                        face = fonts.find(_DRAWING + script)
                        typeface = face.get("typeface") if face is not None else None
                        if typeface:
                            theme[weight + script] = typeface
        elif kind in _FONT_RUN_PARTS:
            shown.append(root)
        else:
            defining.append(root)
    counted: dict[str, list[int]] = {}

    def count(scope: Any, column: int) -> None:
        for fonts in scope.iter(qn("w:rFonts")):
            names = {fonts.get(qn("w:" + attribute)) for attribute in _FONT_ATTRIBUTES}
            for attribute in _THEME_ATTRIBUTES:
                reference = fonts.get(qn("w:" + attribute))
                if reference:
                    weight = "major" if reference.startswith("major") else "minor"
                    script = _THEME_SCRIPTS.get(reference[len(weight) :])
                    names.add(theme.get(weight + script) if script else None)
            for name in names:
                if name:
                    counted.setdefault(name, [0, 0])[column] += 1

    named: set[str] = set()
    for root in shown:
        count(root, 0)
        for tag in ("w:pStyle", "w:rStyle", "w:tblStyle"):
            named.update(node.get(qn("w:val")) or "" for node in root.iter(qn(tag)))
    for root in defining:
        styles = {style.get(qn("w:styleId")): style for style in root.iter(qn("w:style"))}
        if not styles:
            count(root, 1)  # numbering levels
            continue
        for defaults in root.iter(qn("w:docDefaults")):
            count(defaults, 1)
        pending = [
            identifier
            for identifier, style in styles.items()
            if identifier in named or style.get(qn("w:default")) in ("1", "true")
        ]
        used: set[str | None] = set()
        while pending:
            identifier = pending.pop()
            if identifier in used or identifier not in styles:
                continue
            used.add(identifier)
            for tag in ("w:basedOn", "w:link"):
                for node in styles[identifier].iter(qn(tag)):
                    pending.append(node.get(qn("w:val")))
        for identifier in used:
            count(styles[identifier], 1)
    return [
        {"name": name, "runs": runs, "definitions": definitions}
        for name, (runs, definitions) in sorted(
            counted.items(), key=lambda item: (-item[1][0], -item[1][1], item[0])
        )
    ]


# ═══════════════════════════════════════════════════════════════════════════════
# IDENTIFIER SHAPES (H11)
# ═══════════════════════════════════════════════════════════════════════════════

# Six digits and seven, joined by a hyphen or dash (the full-width hyphen
# too), spaces or nothing, and not part of a longer run of digits. A
# no-break space is a space. Any script's digits are read.
_REGISTRATION_RE = re.compile(
    r"(?<![\d-])(\d{6})(?:[ \u00a0]?[-‐‑–−－][ \u00a0]?|[ \u00a0]?)(\d{7})(?![\d-])"
)
_RESIDENT_WEIGHTS = (2, 3, 4, 5, 6, 7, 8, 9, 2, 3, 4, 5)
_CORPORATE_WEIGHTS = (1, 2) * 6
# Seventh digit to the century of birth: 1, 2, 5, 6 for the 1900s and 3, 4,
# 7, 8 for the 2000s; 5 to 8 are foreigner registration numbers.
_CENTURIES = {
    "1": 1900,
    "2": 1900,
    "5": 1900,
    "6": 1900,
    "3": 2000,
    "4": 2000,
    "7": 2000,
    "8": 2000,
}
_MONTH_DAYS = (31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31)
# Numbers given since October 2020 have random digits and no check digit.
_NO_CHECK_SINCE = (2020, 10)
_KEPT_DIGITS = 2


def identifier_shapes(doc: DocxDocument) -> list[dict[str, Any]]:
    """List the resident and foreigner registration numbers a document shows (review H11).

    Owner decision HD7 (2026-12-10): these numbers only. Phone numbers,
    e-mail addresses, bank accounts and postal addresses stand in letters
    and term sheets by right and are not listed. Every part's shown text is
    read, code included (`_shown_parts`). A number is six digits and seven,
    joined by a hyphen or dash (the full-width hyphen too), a space (a
    no-break space too) or nothing, whose first six are a date, whose seventh
    digit is 1 to 8 and whose last is the check digit of a resident
    registration number (1 to 4) or of a foreigner registration number (5 to
    8). A number of a birth from October 2020 on is listed without that
    test: those numbers have no check digit. A number that fails the test
    and has the check digit of a corporate registration number is that, and
    is not listed; one that passes both is listed with `also_corporate`.

    The list never repeats a number: `masked`, `context` and `heading` keep
    its first two digits and its shape. The other lists quote the document
    as well; the runner passes them through `mask_identifiers` before it
    reports.

    Args:
        doc: Open document to read without modifying it.

    Returns:
        One entry per number, in reading order: `kind`
        (`resident_registration` or `foreigner_registration`), `masked`,
        `check` (`valid`, or `none` for a birth from October 2020 on),
        `also_corporate`, `part`, `heading` and `context`.
    """
    found: list[dict[str, Any]] = []
    for label, paragraphs in _shown_parts(doc).items():
        for text, heading in paragraphs:
            shown = _REGISTRATION_RE.sub(lambda number: _masked(number.group()), text)
            for match in _REGISTRATION_RE.finditer(text):
                digits = [
                    unicodedata.digit(character) for character in match.group(1) + match.group(2)
                ]
                judged = _registration_kind(digits)
                if judged is None:
                    continue
                kind, check, corporate = judged
                found.append(
                    {
                        "kind": kind,
                        "masked": _masked(match.group()),
                        "check": check,
                        "also_corporate": corporate,
                        "part": label,
                        "heading": heading and _listed_masked(heading),
                        "context": _context(shown, match.start(), match.end()),
                    }
                )
    return found


def mask_identifiers(value: Any) -> Any:
    """A copy of a result value with every registration number it quotes masked.

    The other lists quote the document's text (a marker's context, a changed
    paragraph, the paragraph nearest to locked wording), so a number
    `identifier_shapes` lists would be repeated there in full. Every string
    of the value, at any depth, has the numbers that check lists masked as
    that check masks them, read through a note mark or a zero-width character
    as it reads them; a number it does not list stays as written.
    Comparisons are made before this, on the text as shown. A change's
    `changed_from` and `changed_to`, and a missing locked paragraph's
    `locked_part` and `shown_part`, are worked out again from the masked
    paragraphs when masking altered them, since the piece that differs can
    be the digits of a number with no shape left to recognise; a difference
    that lies inside a masked number leaves both empty.

    Args:
        value: A list, a mapping, a string or any other JSON value.

    Returns:
        The value with its strings masked; keys and other values as given.
    """
    if isinstance(value, str):
        return _listed_masked(value)
    if isinstance(value, dict):
        masked = {key: mask_identifiers(item) for key, item in value.items()}
        if "changed_from" in value and any(
            masked.get(side) != value.get(side) for side in ("before", "after")
        ):
            before, after = masked["before"], masked["after"]
            masked["changed_from"], masked["changed_to"] = _differing_middle(before[0], after[0])
        if "locked_part" in value and any(
            masked.get(side) != value.get(side) for side in ("text", "nearest")
        ):
            masked["locked_part"], masked["shown_part"] = _differing_middle(
                _squeezed(_plain_text(masked["text"])), _squeezed(masked["nearest"]["text"])
            )
        return masked
    if isinstance(value, list):
        return [mask_identifiers(item) for item in value]
    return value


# A paragraph is quoted once for each of its findings, one after the other.
@functools.lru_cache(maxsize=1)
def _listed_masked(text: str) -> str:
    """A text with the numbers `identifier_shapes` lists masked, each character in its place.

    A number is read as that check reads it: through note marks and pictures
    (U+FFFC) and the characters Word shows as nothing, which stay where they
    stand. Every digit past a number's first two becomes `*`, so that a piece
    cut from the result holds none of them.
    """
    if _OBJECT not in text and _ZERO_WIDTH.isdisjoint(text):
        return _REGISTRATION_RE.sub(_masked_if_listed, text)
    kept = [
        index
        for index, character in enumerate(text)
        if character != _OBJECT and character not in _ZERO_WIDTH
    ]
    masked = _REGISTRATION_RE.sub(_masked_if_listed, "".join(text[index] for index in kept))
    characters = list(text)
    for index, character in zip(kept, masked, strict=True):
        characters[index] = character
    return "".join(characters)


def _masked_if_listed(number: re.Match[str]) -> str:
    """The number masked when `identifier_shapes` lists it, else as written."""
    digits = [unicodedata.digit(character) for character in number.group(1) + number.group(2)]
    return number.group() if _registration_kind(digits) is None else _masked(number.group())


def _masked(number: str) -> str:
    """A number with every digit after its first two as `*`, its shape kept."""
    kept = 0
    masked = []
    for character in number:
        if character.isdigit():
            kept += 1
            masked.append(character if kept <= _KEPT_DIGITS else "*")
        else:
            masked.append(character)
    return "".join(masked)


def _registration_kind(digits: list[int]) -> tuple[str, str, bool] | None:
    """How thirteen digits read as a registration number, or None when they do not.

    Returns:
        The kind, `valid` or `none` for the check digit, and whether the
        digits are a valid corporate registration number as well.
    """
    century = _CENTURIES.get(str(digits[6]))
    if century is None:
        return None
    year = century + digits[0] * 10 + digits[1]
    month, day = digits[2] * 10 + digits[3], digits[4] * 10 + digits[5]
    if not 1 <= month <= 12 or not 1 <= day <= _MONTH_DAYS[month - 1]:
        return None
    leap = year % 4 == 0 and (year % 100 != 0 or year % 400 == 0)
    if (month, day) == (2, 29) and not leap:
        return None
    foreigner = digits[6] >= 5
    kind = "foreigner_registration" if foreigner else "resident_registration"
    check = (11 - sum(a * b for a, b in zip(digits, _RESIDENT_WEIGHTS, strict=False)) % 11) % 10
    if foreigner:
        check = (check + 2) % 10
    corporate = 0
    for digit, weight in zip(digits, _CORPORATE_WEIGHTS, strict=False):
        corporate += digit * weight
    is_corporate = (10 - corporate % 10) % 10 == digits[12]
    if check == digits[12]:
        return kind, "valid", is_corporate
    if (year, month) >= _NO_CHECK_SINCE and not is_corporate:
        return kind, "none", False
    return None
