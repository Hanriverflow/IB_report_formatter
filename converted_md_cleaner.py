"""
Converted Markdown cleanup for term-sheet input (opt-in MD -> MD).

External HWP/Word converters write a term sheet's chapter titles as bold
numbered sentences, turn an "appendix" band into a one-row table and leave the
cover (confidentiality label, title, date, logo, disclaimer) at the top of the
body. `clean_converted_term_sheet` rewrites such Markdown into `term-sheet`
input and reports every line it moves, rewrites, removes or keeps undecided.

The parser never promotes short numbered text to headings by default
(AGENTS.md), so this cleanup runs only when a user asks for it:
`md-format input.md output.md --converted-term-sheet`.

Changelog (converted input):
    - FIXED: a line an HTML comment touches is read as the parser shows it,
      without its comments: `## Title <!-- note -->` is a chapter, also up
      to three spaces in like a heading without a comment, and a moved or
      promoted line keeps its comments where they were. Hidden text is never
      read or moved.
    - FIXED: recognize verified exporter preambles, heading-shaped cover dates,
      plain title / Term Sheet / date covers and numbered chapters before images.
    - NEW: chapter headings from bold numbered lines or numbered lines followed
      by a table; one-row band tables become headings; cover lines before the
      first chapter move to frontmatter; unclear lines stay and are reported.
    - Only top-level blocks change: indented code, list and quote blocks
      (nested ones included), fences and whole HTML tables (balanced, comments
      and attributes skipped) are left as written, except that a one-row table
      with plain text (HTML: one `<p>` and formatting tags at most) can become a
      band heading; any ATX heading ends a paragraph and the cover.
    - Frontmatter follows the parser: `---` closers (`...` is rewritten and
      reported), case-insensitive keys, and a block-YAML rewrite (reported)
      for flow style or when new keys cannot be appended; escaped `\\<br>` is
      not a hard break; multi-line changes report their line range.
"""

import html
import re
from collections import Counter
from dataclasses import dataclass, field
from typing import Any

import yaml

from md_parse_html_tables import HtmlTableParser
from md_parser import MarkdownParser

# ═══════════════════════════════════════════════════════════════════════════════
# PATTERNS
# ═══════════════════════════════════════════════════════════════════════════════

_FENCE_RE = re.compile(r"^ {0,3}(`{3,}|~{3,})")
_ATX_RE = re.compile(r"^ {0,3}#{1,6}(?:\s|$)")
_HEADING_START_RE = re.compile(r"^ {0,3}\S")  # where a heading line may start
_DELIMITER_CELL_RE = re.compile(r"^\s*:?-+:?\s*$")
_CELL_SPLIT_RE = re.compile(r"(?<!\\)\|")
_CHAPTER_RE = re.compile(r"^(\d{1,2})\\?\.\s+(.{1,40})$")
# A heading's text as the engine shows it (`MarkdownParser.H1_PATTERN` and the
# others, on the stripped line): everything after the marker, a closing `#` run
# included, so a moved title or a verified outline item is the text shown.
_HEADING_RE = re.compile(r"^(#{1,6})\s+(.*?)\s*$")
_NUMBERED_H1_RE = re.compile(r"^#\s+\d{1,2}\\?\.\s")
_BR_TAG_RE = re.compile(r"<br\s*/?>$", re.IGNORECASE)
_IMAGE_RE = re.compile(
    r"!\[[^\]]*\]\((?:<[^>]*>|[^)\s]*)(?:\s+\"[^\"]*\")?\)(?:\{[^}]*\})?|<img\b[^>]*>",
    re.IGNORECASE,
)
_IMAGE_SOURCE_RE = re.compile(r"\]\(<?([^)\s>]*)|\bsrc\s*=\s*[\"']([^\"']*)", re.IGNORECASE)
_EMPHASIS_EDGE_RE = re.compile(r"^[*_\s]+|[*_\s]+$")
_CONFIDENTIAL_RE = re.compile(r"confidential|대외비", re.IGNORECASE)
_DATE_RE = re.compile(
    r"^\d{4}\s*(?:[.\-/]|년)\s*\d{1,2}\s*(?:[.\-/]|월)\s*(?:\d{1,2}\s*(?:일|\.)?)?\s*"
    r"(?:\([월화수목금토일]\))?$"
)
_CONTAINER_RE = re.compile(r"^ {0,3}(?:>|[-+*](?:\s|$))")  # block quote or bullet item
_ORDERED_ITEM_RE = re.compile(r"^ {0,3}\d{1,9}[.)](?:\s|$)")
_TABLE_OPEN_RE = re.compile(r"<table\b", re.IGNORECASE)
# Comments first, then whole tags (quoted attribute values may hold `>` or `</table>`).
# The parser's own pattern, so the cleaner and the converter cannot read tags apart.
_HTML_TOKEN_RE = HtmlTableParser.TOKEN_RE
# Characters the inline parser may read as syntax (emphasis, LaTeX, super/subscript, code,
# links, escapes, HTML); a band heading holding any of them could change meaning.
_INLINE_SYNTAX_RE = re.compile(r"[<>*_`\[\]\\|$~^]|&[#\w]+;")
_BLOCK_KEY_RE = re.compile(r"^[^\s{\[#][^:]*:(?:\s|$)")  # `key:` at column 0 (block-style YAML)
_HTML_ROW_RE = re.compile(r"<tr\b", re.IGNORECASE)
_HTML_CELL_RE = re.compile(
    r"<t([dh])\b(?:[^>\"']|\"[^\"]*\"|'[^']*')*>(.*?)</t\1\s*>", re.IGNORECASE | re.DOTALL
)
_HTML_PARAGRAPH_RE = re.compile(
    r"<p\b(?:[^>\"']|\"[^\"]*\"|'[^']*')*>(.*)</p\s*>", re.IGNORECASE | re.DOTALL
)
# Formatting-only tags whose text reads the same inside a bold heading; any other tag
# (breaks, super/subscript, links, blocks) keeps the table as written.
_BAND_INLINE_TAGS = frozenset({"span", "font", "b", "strong", "i", "em", "u"})
_TABLE_STRUCTURE_TAGS = frozenset({"table", "thead", "tbody", "tfoot", "tr", "colgroup", "col"})

_CONFIDENTIAL_MAX_CHARS = 40
_DISCLAIMER_MIN_CHARS = 80
_QUOTE_CHARS = 60
_FRONTMATTER_ORDER = ("profile", "title", "subtitle", "date", "confidential_label", "disclaimer")
_EXPORT_METADATA_RE = re.compile(
    r"^\[포맷:\s*(?:DOCX|HWPX?)(?:\s*\|\s*(?:페이지|제목|작성자):[^\[\]|]*)+\]$"
)
_EXPORT_OUTLINE_RE = re.compile(r"^(?:📑\s*)?문서 구조:\s*$")
_OUTLINE_ITEM_RE = re.compile(r"^(?: {4})*- (\S.*?)\s*$")
_TERM_SHEET_RE = re.compile(r"^Term\s+Sheet$", re.IGNORECASE)


# ═══════════════════════════════════════════════════════════════════════════════
# DATA MODELS
# ═══════════════════════════════════════════════════════════════════════════════


@dataclass(frozen=True)
class CleanupNote:
    """One reported change or decision.

    Attributes:
        line: One-based first input line; 0 when not tied to a line.
        message: What was moved, rewritten, removed, kept or is missing.
        last: One-based last input line of a multi-line change; 0 for one line.
    """

    line: int
    message: str
    last: int = 0


@dataclass
class ConvertedCleanupReport:
    """Every change the cleanup made, plus the lines it left undecided."""

    notes: list[CleanupNote] = field(default_factory=list)

    def add(self, line: int, message: str, last: int = 0) -> None:
        """Record one note; lines are one-based, 0 for document-level notes."""
        self.notes.append(CleanupNote(line, message, last if last > line else 0))

    def lines(self) -> list[str]:
        """Printable report lines: line-bound notes in input order, then the rest."""
        ordered = sorted(self.notes, key=lambda note: (note.line == 0, note.line))
        return [
            (f"lines {note.line}-{note.last}: " if note.last else f"line {note.line}: ")
            + note.message
            if note.line
            else note.message
            for note in ordered
        ]


@dataclass
class _Block:
    """Consecutive source lines of one kind: text, pipe, html, fence, indented or comment."""

    kind: str
    start: int  # zero-based index into the body lines
    lines: list[str]
    gap: list[str]  # blank lines before the block
    removed: list[bool] = field(default_factory=list)
    band: bool = False  # a one-row table kept as a table; it still ends the cover
    # Per line, the `(start, end)` columns an HTML comment hides from the parser.
    hidden: list[list[tuple[int, int]]] = field(default_factory=list)

    def __post_init__(self) -> None:
        self.removed = [False] * len(self.lines)
        if len(self.hidden) != len(self.lines):
            self.hidden = [[] for _ in self.lines]

    @property
    def shown(self) -> list[str]:
        """The lines as the parser shows them: every HTML comment left out."""
        return [
            _without(line, columns) for line, columns in zip(self.lines, self.hidden, strict=True)
        ]

    @property
    def top_level(self) -> bool:
        """True when the block starts at column 0 (not a list continuation)."""
        return not self.lines[0][:1].isspace()

    @property
    def container(self) -> bool:
        """A block quote or bullet item, an ordered item with indented continuation
        lines, or any block holding an indented list item or quote.

        A lone ordered-looking line stays eligible: converters write dates
        (`2026. 9. 29.`) and chapter titles (`1. 개요`) that way.
        """
        first, rest = self.lines[0], self.lines[1:]
        if _CONTAINER_RE.match(first):
            return True
        if any(
            line[:1].isspace()
            and (_CONTAINER_RE.match(line.lstrip()) or _ORDERED_ITEM_RE.match(line.lstrip()))
            for line in rest
        ):
            return True
        return bool(_ORDERED_ITEM_RE.match(first)) and any(line[:1].isspace() for line in rest)


@dataclass
class _CoverMove:
    """Cover lines that become one frontmatter value, applied after the scan."""

    block: _Block
    indexes: tuple[int, ...]
    key: str
    value: str


# ═══════════════════════════════════════════════════════════════════════════════
# PUBLIC API
# ═══════════════════════════════════════════════════════════════════════════════


def clean_converted_term_sheet(text: str) -> tuple[str, ConvertedCleanupReport]:
    """Rewrite converter-shaped Markdown into term-sheet input.

    Only top-level blocks change. Chapter headings: a one-line paragraph
    `1. Title` (at most 40 characters after the number; `1\\.` too) becomes
    `## 1. Title` when it is bold or the next block is a table or a standalone
    image. Recognized external-converter metadata at the start is removed;
    its outline is removed only when all entries occur as actual headings.
    A plain title / Term Sheet / date sequence is also a cover. A table with a
    header row and no body rows (an HTML one only when its cells hold plain
    text and nothing is outside them) becomes a `##` heading of its non-empty
    cells joined by ` | `. Blocks before the first heading of level 2 or
    more (or a numbered level-1 heading) are the cover; list and quote blocks
    there stay. The first
    confidentiality line becomes `confidential_label` (identical repeats are
    removed), the leading run of bold lines (or a level-1 heading) becomes
    `title` then `subtitle`, a date line `date`, paragraphs of 80 characters
    or more `disclaimer`; images are removed and reported for the house
    `style.logo`. Other lines stay and are reported. `prepared_by` is never
    inferred. Existing frontmatter lines and keys (case-insensitive) are kept,
    and a cover line whose key is already set stays in the body. Fenced and
    indented code is never changed. A line an HTML comment touches is read as
    the parser shows it, without its comments; hidden text is never read or
    moved, and a comment on a moved or promoted line stays where it was.

    Args:
        text: Converted Markdown, with or without frontmatter.

    Returns:
        The cleaned Markdown and the report of every change.

    Raises:
        ValueError: Existing frontmatter is not valid YAML or not a mapping.
    """
    report = ConvertedCleanupReport()
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    front_lines, existing, offset = _read_frontmatter(lines, report)
    _remove_exporter_preamble(lines, offset, report)
    blocks, trailing = _split_blocks(lines[offset:])

    _promote_chapter_headings(blocks, offset, report)
    _convert_band_tables(blocks, offset, report)
    fields = _extract_cover(blocks, existing, offset, report)

    if "profile" not in existing:
        fields = {"profile": "term-sheet", **fields}
        report.add(0, 'frontmatter profile <- "term-sheet"')
    elif existing["profile"] != "term-sheet":
        report.add(
            0,
            f'frontmatter profile is {_quote(str(existing["profile"]))}; term-sheet input needs "term-sheet"',
        )
    _report_missing(existing, fields, report)

    front = _write_frontmatter(front_lines, fields, report)
    output = front + ([""] if front else []) + _join_blocks(blocks, trailing)
    return "\n".join(output).rstrip("\n") + "\n", report


# ═══════════════════════════════════════════════════════════════════════════════
# BLOCKS
# ═══════════════════════════════════════════════════════════════════════════════


def _read_frontmatter(
    lines: list[str], report: ConvertedCleanupReport
) -> tuple[list[str], dict[str, Any], int]:
    """Return the frontmatter lines (with fences), its lower-cased mapping and the body start.

    The parser only closes frontmatter with `---`, so a YAML `...` closer is
    rewritten to `---` and reported.
    """
    if not lines or lines[0].strip() != "---":
        return [], {}, 0
    for index in range(1, len(lines)):
        closer = lines[index].strip()
        if closer in ("---", "..."):
            try:
                data = yaml.safe_load("\n".join(lines[1:index])) or {}
            except yaml.YAMLError as exc:
                raise ValueError(f"existing frontmatter is not valid YAML: {exc}") from exc
            if not isinstance(data, dict):
                raise ValueError("existing frontmatter must be a YAML mapping")
            front = lines[: index + 1]
            if closer == "...":
                front[-1] = "---"
                report.add(
                    index + 1,
                    'frontmatter closer "..." -> "---" (the parser closes frontmatter with ---)',
                )
            existing = {
                str(key).strip().lower(): value for key, value in data.items() if key is not None
            }
            return front, existing, index + 1
    return [], {}, 0


def _indent(line: str) -> int:
    return len(line.expandtabs(4)) - len(line.expandtabs(4).lstrip())


def _is_pipe_row(line: str) -> bool:
    return _indent(line) <= 3 and line.lstrip().startswith("|")


def _row_cells(line: str) -> list[str]:
    cells = _CELL_SPLIT_RE.split(line.strip())
    if cells and not cells[0].strip():
        cells = cells[1:]
    if cells and not cells[-1].strip():
        cells = cells[:-1]
    return [cell.strip() for cell in cells]


def _is_delimiter_row(line: str) -> bool:
    cells = _row_cells(line)
    return "|" in line and bool(cells) and all(_DELIMITER_CELL_RE.match(cell) for cell in cells)


def _starts_pipe_table(lines: list[str], index: int) -> bool:
    return (
        _is_pipe_row(lines[index])
        and index + 1 < len(lines)
        and _is_delimiter_row(lines[index + 1])
    )


def _starts_html_table(line: str) -> bool:
    return _indent(line) <= 3 and line.lstrip().lower().startswith("<table")


def _closes_fence(line: str, marker: str) -> bool:
    stripped = line.strip()
    return len(stripped) >= len(marker) and set(stripped) == {marker[0]} and _indent(line) <= 3


def _html_table_end(lines: list[str], index: int) -> int:
    """Exclusive end line of the balanced HTML table opening at `index`.

    Comments and quoted attribute values are skipped; an unclosed table runs
    to the end of the document. The parser reads the same boundary, so the
    cleaner and the converter agree on which lines are the table.
    """
    end = HtmlTableParser.block_end(lines, index)
    return len(lines) if end is None else end


def _hidden_columns(lines: list[str], spans: list[tuple[int, int]]) -> list[list[tuple[int, int]]]:
    """Per line, the `(start, end)` columns that comment spans cover.

    Spans are offsets in the lines joined by newlines, sorted and apart
    (`MarkdownParser.comment_spans`); the newlines themselves stay lines.
    """
    starts: list[int] = []
    offset = 0
    for text in lines:
        starts.append(offset)
        offset += len(text) + 1
    columns: list[list[tuple[int, int]]] = [[] for _ in lines]
    row = 0
    for start, end in spans:
        while row + 1 < len(lines) and starts[row + 1] <= start:
            row += 1
        line = row
        while line < len(lines) and starts[line] < end:
            first = max(start, starts[line]) - starts[line]
            last = min(end, starts[line] + len(lines[line])) - starts[line]
            if last > first:
                columns[line].append((first, last))
            line += 1
    return columns


def _without(line: str, columns: list[tuple[int, int]]) -> str:
    """A line without its hidden columns: the text the parser shows."""
    pieces: list[str] = []
    last = 0
    for start, end in columns:
        pieces.append(line[last:start])
        last = end
    pieces.append(line[last:])
    return "".join(pieces)


def _starts_block(lines: list[str], shown: list[str], index: int, comment_starts: set[int]) -> bool:
    """A line that interrupts a paragraph: fence, ATX heading or table, or a line
    a comment opens on that shows nothing or a heading.

    The parser reads a paragraph on through a line whose comment leaves other
    text (`text <!-- note -->`); a line that shows nothing is a blank line to it.
    """
    line = lines[index]
    if (
        _FENCE_RE.match(line)
        or _ATX_RE.match(line)
        or _starts_html_table(line)
        or _starts_pipe_table(lines, index)
    ):
        return True
    if index not in comment_starts:
        return False
    view = shown[index].strip()
    return not view or bool(_ATX_RE.match(view))


def _continues(
    lines: list[str], shown: list[str], index: int, comment_starts: set[int], in_container: bool
) -> bool:
    """Whether line `index` runs on in the paragraph before it."""
    if index >= len(lines):
        return False
    line = lines[index]
    return (
        bool(line.strip())
        and not _starts_block(lines, shown, index, comment_starts)
        and (in_container or line[:1].isspace() or not _CONTAINER_RE.match(line))
    )


def _split_blocks(lines: list[str]) -> tuple[list[_Block], list[str]]:
    """Split body lines into blocks; returns the blocks and the trailing blank lines.

    A block that an HTML comment touches, as the parser reads comments
    (`MarkdownParser.comment_spans`: never in code, an escaped `\\<!--` or an
    inline code span), takes every line the comment reaches and is a `comment`
    block, kept as written unless its shown text is moved or promoted. When
    its last line shows text that is not a heading, it runs on through the
    lines the parser reads as the same paragraph. Each block records the
    columns its comments hide (`_Block.hidden`), so the rules read only what
    the parser shows (`_shown_rows`, `_shown_heading`). A table that holds a
    comment wholly inside keeps its kind; its band cells refuse the comment.
    """
    hidden = _hidden_columns(lines, MarkdownParser.comment_spans(lines))
    shown = [_without(line, columns) for line, columns in zip(lines, hidden, strict=True)]
    comments = MarkdownParser.comment_line_ranges(lines)  # sorted, never overlapping
    comment_starts = {first for first, _ in comments}
    pending = 0  # the first comment that can still touch a block
    blocks: list[_Block] = []
    gap: list[str] = []
    index = 0
    while index < len(lines):
        line = lines[index]
        if not line.strip():
            gap.append(line)
            index += 1
            continue
        fence = _FENCE_RE.match(line)
        end = index + 1
        if fence:
            while end < len(lines) and not _closes_fence(lines[end], fence.group(1)):
                end += 1
            kind, end = "fence", min(end + 1, len(lines))
        elif _indent(line) >= 4:  # indented code or a list continuation: never changed
            while end < len(lines) and lines[end].strip() and _indent(lines[end]) >= 4:
                end += 1
            kind = "indented"
        elif _starts_html_table(line):
            kind, end = "html", _html_table_end(lines, index)
        elif index in comment_starts:
            kind = "comment"
        elif _starts_pipe_table(lines, index):
            end = index + 2
            while end < len(lines) and _is_pipe_row(lines[end]):
                end += 1
            kind = "pipe"
        else:
            if not _ATX_RE.match(line):  # a heading is a block of its own
                # A quote or bullet line at column 0 starts its own (container)
                # block, which keeps following quote/bullet lines and lazy
                # continuations; indented ones stay with the block they continue.
                in_container = bool(_CONTAINER_RE.match(line))
                while _continues(lines, shown, end, comment_starts, in_container):
                    end += 1
            kind = "text"
        base = kind
        while pending < len(comments) and comments[pending][1] <= index:
            pending += 1
        while True:
            scanned, touched = end, False
            while pending < len(comments) and comments[pending][0] < end:
                end, touched = max(end, comments[pending][1]), True
                pending += 1
            if touched and (kind in ("text", "comment", "indented") or end > scanned):
                kind = "comment"
            tail = shown[end - 1].strip()
            if (
                kind != "comment"
                or base not in ("text", "comment")
                or not tail
                or _ATX_RE.match(tail)
                or not _continues(lines, shown, end, comment_starts, False)
            ):
                break
            while _continues(lines, shown, end, comment_starts, False):
                end += 1
        blocks.append(_Block(kind, index, lines[index:end], gap, hidden=hidden[index:end]))
        gap = []
        index = end
    return blocks, gap


def _join_blocks(blocks: list[_Block], trailing: list[str]) -> list[str]:
    """Reassemble kept lines; a removed block takes its preceding blank lines with it."""
    output: list[str] = []
    for block in blocks:
        kept = [
            line for line, removed in zip(block.lines, block.removed, strict=False) if not removed
        ]
        if kept:
            output.extend((block.gap if output else []) + kept)
    return output + trailing


def _span(block: _Block, offset: int) -> tuple[int, int]:
    """One-based first and last input lines of a block."""
    first = offset + block.start + 1
    return first, first + len(block.lines) - 1


def _shown_rows(block: _Block) -> list[tuple[int, str]] | None:
    """The lines the cover and chapter rules read in a block, with their indexes.

    A top-level text block outside lists and quotes gives every line as
    written. A comment block that starts at column 0 gives the one line the
    parser shows there, stripped and without its comments, when that is the
    block's only shown text and not a list or quote item; its hidden text is
    never read. Any other block gives None and is kept whole.
    """
    if block.kind == "text":
        return list(enumerate(block.lines)) if block.top_level and not block.container else None
    if block.kind != "comment" or not block.top_level:
        return None
    rows = [(index, line.strip()) for index, line in enumerate(block.shown) if line.strip()]
    if len(rows) != 1 or _CONTAINER_RE.match(rows[0][1]):
        return None
    return rows


def _one_line(block: _Block) -> tuple[int, str] | None:
    """The index and text of the one line a block gives (`_shown_rows`), else None."""
    rows = _shown_rows(block)
    return rows[0] if rows is not None and len(rows) == 1 else None


def _shown_heading(block: _Block) -> str | None:
    """The ATX heading a block shows, without its indent, or None.

    A one-line text block shows its line (up to three spaces in). A comment
    block that starts up to three spaces in, as a heading line may, shows
    its first line with shown text, as the parser reads it: stripped and
    without comments, so `## Title <!-- note -->` and
    `<!-- note --> ## Title` are headings, indented or not. Four spaces in,
    a block is indented, with a comment or without, and never a chapter.
    """
    if block.kind == "text" and len(block.lines) == 1:
        line = block.lines[0]
    elif block.kind == "comment" and _HEADING_START_RE.match(block.lines[0]):
        line = next((view.strip() for view in block.shown if view.strip()), "")
    else:
        return None
    return line.lstrip() if _ATX_RE.match(line) else None


def _shown_columns(line: str, columns: list[tuple[int, int]]) -> list[int]:
    """The column of each character a line shows, in order."""
    hidden = {column for start, end in columns for column in range(start, end)}
    return [column for column in range(len(line)) if column not in hidden]


def _replace_shown(block: _Block, index: int, text: str) -> bool:
    """Put `text` in place of the text a line shows; its comments stay where they are.

    Returns False, changing nothing, when a comment lies inside the shown
    text (`1. Ti<!-- note -->tle`): no place for the comment is right then.
    """
    line, columns = block.lines[index], block.hidden[index]
    if not columns:  # a line without comments is rewritten whole, as before
        block.lines[index] = text
        return True
    shown = _shown_columns(line, columns)
    view = "".join(line[column] for column in shown)
    first, last = len(view) - len(view.lstrip()), len(view.rstrip())
    if first >= last:
        return False
    start, end = shown[first], shown[last - 1] + 1
    if end - start != last - first:
        return False
    block.lines[index] = line[:start] + text + line[end:]
    shift = len(text) - (end - start)
    block.hidden[index] = [
        (left + shift, right + shift) if left >= end else (left, right) for left, right in columns
    ]
    return True


def _take_line(block: _Block, index: int, line_no: int, report: ConvertedCleanupReport) -> None:
    """Take a moved or removed line out of the body.

    A line without comments goes. A line with them keeps only the comments,
    in their order, and that is reported: the parser showed none of them, so
    they stay where they were and nothing hidden reaches the frontmatter.
    """
    columns = block.hidden[index]
    if not columns:
        block.removed[index] = True
        return
    line = block.lines[index]
    block.lines[index] = "".join(line[start:end] for start, end in columns)
    position, moved = 0, []
    for start, end in columns:
        moved.append((position, position + end - start))
        position += end - start
    block.hidden[index] = moved
    report.add(line_no, f"kept the HTML comment of that line: {_quote(block.lines[index])}")


def _remove_exporter_preamble(
    lines: list[str], offset: int, report: ConvertedCleanupReport
) -> None:
    """Blank a converter's leading banner and, when verified, its outline.

    The first non-blank body line must be a whole `[포맷: DOCX|HWP|HWPX | 페이지:
    … | 제목: … | 작성자: …]` banner; the banners right after it (blank lines
    between) are the same preamble and go too, so a second pass changes
    nothing. A `문서 구조:` outline right after them is removed only when every
    item, counted with repeats, is the text of a top-level one-line heading
    outside code, lists, quotes, tables and comments, as the engine shows that
    text (a closing `#` run included), and no HTML comment follows (a comment
    could hide a heading the outline names). Anything else is kept and
    reported. Lines are blanked, not deleted, so every report keeps its input
    line number.
    """

    def next_line(after: int) -> int | None:
        return next((i for i in range(after, len(lines)) if lines[i].strip()), None)

    start = next_line(offset)
    if start is None or not _EXPORT_METADATA_RE.fullmatch(lines[start]):
        return
    while start is not None and _EXPORT_METADATA_RE.fullmatch(lines[start]):
        lines[start] = ""
        report.add(start + 1, "removed external converter metadata banner")
        start = next_line(start + 1)
    if start is None or not _EXPORT_OUTLINE_RE.fullmatch(lines[start]):
        return
    end = start + 1
    entries: list[str] = []
    while end < len(lines) and lines[end].strip():
        item = _OUTLINE_ITEM_RE.fullmatch(lines[end])
        if item is None:
            report.add(start + 1, "kept converter outline: it contains non-outline text")
            return
        entries.append(item.group(1))
        end += 1
    # This block scanner deliberately preserves raw HTML. If comments occur,
    # it cannot prove which heading-looking lines the parser will hide; keep
    # the outline rather than infer that its only copy survives in the body.
    if MarkdownParser.comment_line_ranges(lines[end:]):
        report.add(
            start + 1, "kept converter outline: HTML comments prevent heading verification", end
        )
        return
    blocks, _ = _split_blocks(lines[end:])
    headings = Counter(
        match.group(2)
        for block in blocks
        if block.kind == "text"
        and block.top_level
        and len(block.lines) == 1
        and not block.container
        if (match := _HEADING_RE.fullmatch(block.lines[0].strip()))
    )
    if not entries or Counter(entries) - headings:
        report.add(
            start + 1, "kept converter outline: not every item matches a document heading", end
        )
        return
    for index in range(start, end):
        lines[index] = ""
    report.add(start + 1, "removed verified converter outline duplicated by document headings", end)


# ═══════════════════════════════════════════════════════════════════════════════
# HEADINGS
# ═══════════════════════════════════════════════════════════════════════════════


def _unbold(line: str) -> str | None:
    """Inner text of a line that is one bold span, otherwise None."""
    stripped = line.strip()
    if len(stripped) > 4 and stripped.startswith("**") and stripped.endswith("**"):
        inner = stripped[2:-2].strip()
        if inner and "**" not in inner:
            return inner
    return None


def _numbered_line(block: _Block) -> re.Match[str] | None:
    """The chapter shape of the one line a block gives (`1. Title`, bold or not)."""
    view = _one_line(block)
    if view is None:
        return None
    inner = _unbold(view[1])
    return _CHAPTER_RE.match(inner if inner is not None else view[1].strip())


def _promote_chapter_headings(
    blocks: list[_Block], offset: int, report: ConvertedCleanupReport
) -> None:
    """`**1. Title**`, or `1. Title` right before a table or a lone image, becomes `## 1. Title`.

    The line is read as the parser shows it; a comment on it stays where it
    was (`1. Title <!-- note -->` becomes `## 1. Title <!-- note -->`).
    """
    for position, block in enumerate(blocks):
        match = _numbered_line(block)
        view = _one_line(block)
        if match is None or view is None:
            continue
        index, shown = view
        source = block.lines[index]
        line_no = offset + block.start + index + 1
        inner = _unbold(shown)
        following = blocks[position + 1] if position + 1 < len(blocks) else None
        before_table = (
            following is not None and following.kind in ("pipe", "html") and following.top_level
        )
        image = _one_line(following) if following is not None else None
        before_image = image is not None and _is_lone_image(_core(image[1]))
        if inner is None and not before_table and not before_image:
            # Left as list text; a chapter title the rules missed is worth a look.
            report.add(
                line_no,
                f"kept numbered line {_quote(source)}: not bold and no table follows; "
                "mark it as a heading if it is a chapter",
            )
            continue
        heading = f"## {match.group(1)}. {match.group(2).strip()}"
        if not _replace_shown(block, index, heading):
            report.add(
                line_no,
                f"kept numbered line {_quote(source)}: an HTML comment lies inside its text; "
                "mark it as a heading if it is a chapter",
            )
            continue
        reason = (
            "bold numbered line"
            if inner is not None
            else "numbered line before an image"
            if before_image
            else "numbered line before a table"
        )
        report.add(line_no, f"heading {_quote(source)} -> {_quote(block.lines[index])} ({reason})")


def _convert_band_tables(blocks: list[_Block], offset: int, report: ConvertedCleanupReport) -> None:
    """A top-level table with a header row and no body rows becomes a `##` heading."""
    for block in blocks:
        if not block.top_level:
            continue
        first, last = _span(block, offset)
        cells: list[str] | None = None
        if block.kind == "pipe" and len(block.lines) == 2:
            cells = [_unbold(cell) or cell for cell in _row_cells(block.lines[0])]
        elif block.kind == "html":
            cells, why = _html_band_cells("\n".join(block.lines))
            if why:
                block.band = True
                report.add(first, f"kept a one-row HTML table: {why}", last)
                continue
        if cells is None:
            continue
        texts = [cell for cell in cells if cell]
        if not texts:
            block.band = True
            report.add(first, "kept a one-row table without text", last)
            continue
        heading = "## " + " | ".join(texts)
        if _INLINE_SYNTAX_RE.search(heading[3:].replace(" | ", " ")):
            # Joined cells (or decoded HTML) could open emphasis, LaTeX or markup in a heading.
            block.band = True
            report.add(
                first, "kept a one-row table: its text has Markdown or HTML characters", last
            )
            continue
        block.kind, block.lines, block.removed, block.hidden = "text", [heading], [False], [[]]
        report.add(first, f"band table -> {_quote(heading)}", last)


def _html_cell_text(content: str) -> str | None:
    """Text of a cell holding at most one `<p>` and formatting-only tags, else None.

    Formatting tags join their text (`1<span>00</span>` is `100`); a break,
    superscript, link, image, comment or block tag would change the text as a
    heading, so such a cell is not converted.
    """
    inner = content.strip()
    paragraph = _HTML_PARAGRAPH_RE.fullmatch(inner)
    if paragraph and not re.search(r"<p\b", paragraph.group(1), re.IGNORECASE):
        inner = paragraph.group(1)
    for token in _HTML_TOKEN_RE.finditer(inner):
        if token.group(2) is None or token.group(2).lower() not in _BAND_INLINE_TAGS:
            return None
    return " ".join(html.unescape(_HTML_TOKEN_RE.sub("", inner)).split())


def _html_band_cells(source: str) -> tuple[list[str] | None, str]:
    """Cell texts of a lone single-row HTML table.

    Returns:
        `(cells, "")` when it can become a heading; `(None, reason)` when it is
        a one-row table that must stay; `(None, "")` when it is not one.
    """
    if len(_TABLE_OPEN_RE.findall(source)) != 1 or len(_HTML_ROW_RE.findall(source)) != 1:
        return None, ""
    if not re.search(r"</table\s*>\s*$", source, re.IGNORECASE):
        return None, "text follows the table"
    outside = _HTML_CELL_RE.sub("", source)
    for token in _HTML_TOKEN_RE.finditer(outside):
        if token.group(2) is None or token.group(2).lower() not in _TABLE_STRUCTURE_TAGS:
            return None, "it has content outside its cells"
    if html.unescape(_HTML_TOKEN_RE.sub("", outside)).strip():
        return None, "it has text outside its cells"
    cells = []
    for _, content in _HTML_CELL_RE.findall(source):
        text = _html_cell_text(content)
        if text is None:
            return None, "a cell has markup other than simple formatting"
        cells.append(text)
    return cells or None, ""


# ═══════════════════════════════════════════════════════════════════════════════
# COVER
# ═══════════════════════════════════════════════════════════════════════════════


def _break_start(line: str) -> int | None:
    """Index of an unescaped trailing hard-break marker (`\\` or `<br>`), else None."""
    text = line.rstrip()
    tag = _BR_TAG_RE.search(text)
    if tag:
        start = tag.start()
    elif text.endswith("\\"):
        start = len(text) - 1
    else:
        return None
    escapes = len(text[:start]) - len(text[:start].rstrip("\\"))
    return start if escapes % 2 == 0 else None


def _core(line: str) -> str:
    """Line without a trailing hard-break marker."""
    start = _break_start(line)
    return (line[:start] if start is not None else line).strip()


def _plain(line: str) -> str:
    """Line text without surrounding emphasis markers."""
    return _EMPHASIS_EDGE_RE.sub("", line)


def _image_sources(line: str) -> list[str] | None:
    """Image sources when the line holds only images (and emphasis), else None."""
    images = _IMAGE_RE.findall(line)
    if not images or _plain(_IMAGE_RE.sub("", line)):
        return None
    sources = []
    for image in images:
        match = _IMAGE_SOURCE_RE.search(image)
        source = next((group for group in match.groups() if group), "") if match else ""
        sources.append(
            "a data: URI" if source.lower().startswith("data:") else source or "an image"
        )
    return sources


def _is_lone_image(line: str) -> bool:
    """Whether a line is exactly one image (emphasis aside) with a destination."""
    images = _IMAGE_RE.findall(line)
    if len(images) != 1 or _plain(_IMAGE_RE.sub("", line)):
        return False
    match = _IMAGE_SOURCE_RE.search(images[0])
    return match is not None and any(match.groups())


def _title_text(line: str) -> str | None:
    """Title candidate: a line that is one bold span, or a level-1 heading."""
    inner = _unbold(line)
    if inner is not None:
        return inner
    heading = _HEADING_RE.match(line)
    if heading and len(heading.group(1)) == 1 and heading.group(2):
        return heading.group(2)
    return None


def _cover_date_text(core: str) -> str | None:
    """The date a cover line holds as its whole text, a date-only heading included."""
    heading = _HEADING_RE.fullmatch(core)
    plain = _plain(heading.group(2) if heading else core)
    return plain if _DATE_RE.fullmatch(plain) else None


def _cover_kind(core: str) -> str | None:
    """Classify one cover line; None when the cleanup cannot tell."""
    plain = _plain(core)
    if _image_sources(core):
        return "image"
    if _CONFIDENTIAL_RE.search(plain) and len(plain) <= _CONFIDENTIAL_MAX_CHARS:
        return "confidential"
    if _cover_date_text(core) is not None:
        return "date"
    if len(plain) >= _DISCLAIMER_MIN_CHARS:
        return "long"
    if _title_text(core) is not None:
        return "title"
    return None


def _paragraph_text(lines: list[str]) -> str:
    """Soft-wrapped lines joined by spaces; hard breaks become line breaks."""
    parts: list[str] = []
    for index, line in enumerate(lines):
        if index:
            parts.append("\n" if _break_start(lines[index - 1]) is not None else " ")
        parts.append(_core(line))
    return "".join(parts)


def _is_term_sheet_line(block: _Block) -> bool:
    """A one-line top-level paragraph or heading that reads `Term Sheet`."""
    view = _one_line(block)
    if view is None:
        return False
    core = _core(view[1])
    return bool(_TERM_SHEET_RE.fullmatch(_plain(_title_text(core) or core)))


def _chapters(blocks: list[_Block]) -> list[bool]:
    """Whether each block is a chapter heading.

    A chapter is an ATX heading of level 2 or more, or a numbered level-1
    heading (up to 3 spaces in), as the parser shows it (`_shown_heading`: a
    comment on the line is left out). A heading that is only a date is a
    cover date instead when the block right before it reads `Term Sheet`, as
    a converter writes a cover (`# Title`, `# Term Sheet`, `### 2027. 03. 15`);
    any other dated heading is a chapter, so a dated section keeps its figure.
    """
    flags: list[bool] = []
    for position, block in enumerate(blocks):
        heading = _shown_heading(block)
        if heading is None:
            flags.append(False)
            continue
        if (
            _cover_date_text(_core(heading)) is not None
            and position > 0
            and _is_term_sheet_line(blocks[position - 1])
        ):
            flags.append(False)
            continue
        flags.append(heading.startswith("##") or bool(_NUMBERED_H1_RE.match(heading)))
    return flags


def _plain_cover_title_blocks(blocks: list[_Block]) -> set[int]:
    """Starts of plain one-line paragraphs that are a title and `Term Sheet`.

    Three adjacent one-line paragraphs, a title, `Term Sheet` and a date, mark
    an unstyled converter cover; the first two are then title lines. Nothing
    else (free text, lists, numbered lines, several lines) is read as a title
    here.
    """
    found: set[int] = set()
    for index in range(len(blocks) - 2):
        trio = blocks[index : index + 3]
        views = [view for block in trio if (view := _one_line(block)) is not None]
        if len(views) != 3:
            continue
        title, subtitle, date = [_core(text) for _, text in views]
        if _ORDERED_ITEM_RE.match(views[0][1]) or _numbered_line(trio[0]):
            continue  # a list item, or a numbered line the chapter rule reports
        plain_title = _title_text(title) or title
        if (
            _TERM_SHEET_RE.fullmatch(_title_text(subtitle) or subtitle)
            and _cover_date_text(date) is not None
            and _cover_kind(title) in {None, "title"}
            and 0 < len(plain_title) <= 255
            and not _INLINE_SYNTAX_RE.search(plain_title)
        ):
            found.update(block.start for block in trio[:2])
    return found


def _extract_cover(
    blocks: list[_Block], existing: dict[str, Any], offset: int, report: ConvertedCleanupReport
) -> dict[str, str]:
    """Move top-level cover lines into frontmatter values.

    Only a document with a chapter heading has a cover. The cover ends at the
    first chapter heading, indented or not, or at a one-row band table kept as
    a table; ending it early only moves fewer lines.
    """
    chapters = _chapters(blocks)
    if not any(chapters):
        report.add(0, "no chapter heading found: cover lines were not moved")
        return {}
    first = next(
        position for position, block in enumerate(blocks) if block.band or chapters[position]
    )
    plain_title_blocks = _plain_cover_title_blocks(blocks[:first])
    moves: list[_CoverMove] = []
    titles: list[_CoverMove] = []
    title_open = True
    label: str | None = None

    def line_no(block: _Block, index: int) -> int:
        return offset + block.start + index + 1

    def keep(block: _Block, index: int, why: str) -> None:
        report.add(line_no(block, index), f"kept {why}: {_quote(block.lines[index])}")

    for block in blocks[:first]:
        rows = _shown_rows(block)
        if rows is None:
            title_open = title_open and not titles
            if block.kind == "text":
                what = "list or quote block" if block.top_level else "indented block"
            else:
                what = {
                    "fence": "code block",
                    "indented": "indented block",
                    "comment": "HTML comment block",
                }.get(block.kind, "table")
            first_line, last_line = _span(block, offset)
            report.add(first_line, f"kept a {what} before the first chapter", last_line)
            continue
        if _numbered_line(block):  # kept, and reported once, by the chapter rule
            title_open = title_open and not titles
            continue
        cores = [_core(line) for _, line in rows]
        kinds = [
            "title" if block.start in plain_title_blocks else _cover_kind(core) for core in cores
        ]
        if set(kinds) <= {None, "long"} and len(_plain(" ".join(cores))) >= _DISCLAIMER_MIN_CHARS:
            indexes = tuple(index for index, _ in rows)
            text = _paragraph_text([line for _, line in rows])
            moves.append(_CoverMove(block, indexes, "disclaimer", text))
            title_open = title_open and not titles
            continue
        for (index, line), core, kind in zip(rows, cores, kinds, strict=True):
            plain = _cover_date_text(core) or _plain(core)
            if line[:1].isspace():  # a continuation line is never moved on its own
                title_open = title_open and not titles
                keep(block, index, "an indented line")
            elif kind == "image":
                for source in _image_sources(core) or []:
                    report.add(
                        line_no(block, index),
                        f"removed cover image {_quote(source)}: set it as the house style.logo if it is the logo",
                    )
                _take_line(block, index, line_no(block, index), report)
            elif kind == "confidential":
                if label is None:
                    label = plain
                    moves.append(_CoverMove(block, (index,), "confidential_label", plain))
                elif plain == label and "confidential_label" not in existing:
                    report.add(
                        line_no(block, index),
                        f"removed repeated confidentiality line {_quote(plain)}",
                    )
                    _take_line(block, index, line_no(block, index), report)
                else:
                    keep(block, index, "another confidentiality line")
            elif kind == "date":
                if any(move.key == "date" for move in moves):
                    keep(block, index, "a second date line")
                else:
                    moves.append(_CoverMove(block, (index,), "date", plain))
            elif kind == "title" and title_open:
                key = "subtitle" if titles else "title"
                titles.append(_CoverMove(block, (index,), key, _title_text(core) or plain))
            elif kind == "long":
                moves.append(_CoverMove(block, (index,), "disclaimer", core))
                title_open = title_open and not titles
            else:
                title_open = title_open and not titles
                keep(
                    block,
                    index,
                    "a bold line after the title" if kind == "title" else "unclassified cover text",
                )
    return _apply_moves(moves + titles, existing, offset, report)


def _apply_moves(
    moves: list[_CoverMove], existing: dict[str, Any], offset: int, report: ConvertedCleanupReport
) -> dict[str, str]:
    """Remove moved lines and collect values; a key already set keeps its lines."""
    values: dict[str, list[str]] = {}
    for move in moves:
        first = offset + move.block.start + move.indexes[0] + 1
        last = offset + move.block.start + move.indexes[-1] + 1
        if move.key in existing:
            source = move.block.lines[move.indexes[0]]
            report.add(first, f"kept (frontmatter already sets {move.key}): {_quote(source)}", last)
            continue
        report.add(first, f"frontmatter {move.key} <- {_quote(move.value)}", last)
        for index in move.indexes:
            _take_line(move.block, index, offset + move.block.start + index + 1, report)
        values.setdefault(move.key, []).append(move.value)
    joiners = {"subtitle": " ", "disclaimer": "\n"}
    return {
        key: joiners.get(key, "").join(values[key]) for key in _FRONTMATTER_ORDER if key in values
    }


def _report_missing(
    existing: dict[str, Any], fields: dict[str, str], report: ConvertedCleanupReport
) -> None:
    if "title" not in existing and "title" not in fields:
        report.add(0, "title not found: add title to the frontmatter")
    if "prepared_by" not in existing:
        report.add(0, "prepared_by is not inferred: add it to the house file or the frontmatter")
    if "disclaimer" not in existing and "disclaimer" not in fields:
        report.add(0, "disclaimer not found: the house file or the frontmatter must supply it")


# ═══════════════════════════════════════════════════════════════════════════════
# OUTPUT
# ═══════════════════════════════════════════════════════════════════════════════


class _FrontmatterDumper(yaml.SafeDumper):
    """Safe dumper writing multi-line strings as literal blocks (local, not global)."""


def _represent_str(dumper: yaml.SafeDumper, value: str) -> yaml.Node:
    return dumper.represent_scalar(
        "tag:yaml.org,2002:str", value, style="|" if "\n" in value else None
    )


_FrontmatterDumper.add_representer(str, _represent_str)


def _dump(data: dict[Any, Any]) -> list[str]:
    text = yaml.dump(
        data, Dumper=_FrontmatterDumper, allow_unicode=True, sort_keys=False, width=4096
    )
    return text.rstrip("\n").split("\n")


def _write_frontmatter(
    front_lines: list[str], fields: dict[str, str], report: ConvertedCleanupReport
) -> list[str]:
    """Existing frontmatter lines unchanged, new keys before the closing fence.

    Flow-style frontmatter (`{title: ...}`), which the parser does not read,
    and frontmatter that appending would not extend to the expected mapping
    are rewritten as block YAML, and the rewrite is reported.
    """
    if not front_lines:
        return ["---", *_dump(fields), "---"] if fields else []
    body = front_lines[1:-1]
    first = next((line for line in body if line.strip() and not line.lstrip().startswith("#")), "")
    block_style = not first or bool(_BLOCK_KEY_RE.match(first))
    if block_style and not fields:
        return front_lines
    original = yaml.safe_load("\n".join(body)) or {}
    if block_style:
        appended = body + _dump(fields)
        try:
            merged = yaml.safe_load("\n".join(appended))
        except yaml.YAMLError:
            merged = None
        if merged == {**original, **fields}:
            return front_lines[:1] + appended + front_lines[-1:]
    report.add(
        0,
        "rewrote the frontmatter as block YAML the parser reads; its comments and layout were not kept",
    )
    return ["---", *_dump({**original, **fields}), "---"]


def _quote(text: str) -> str:
    text = " ".join(text.split())
    return '"' + (text if len(text) <= _QUOTE_CHARS else text[: _QUOTE_CHARS - 1] + "…") + '"'
