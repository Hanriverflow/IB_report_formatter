"""Shared document model for Markdown-to-Word rendering.

Changelog (quality hardening):
    - Preserve inferred IB subtitle headings for cover-free rendering.
    - Add chart specifications with retained source for opt-in rendering.
    - Retain original confirmation fences for lossless term-sheet fallback.
    - Carry an optional table note rendered below the table in every profile.
    - Carry explicit totals/subtotal body rows and a per-table negative-number style.

Changelog (captions):
    - Tables and figures with a reference ID (`NumberedTable`, `Figure`) and the
      render-time caption number run; subclasses keep models without IDs unchanged.
    - `CrossReference` runs for `@tbl-…` / `@fig-…` in body text.
    - Review fixes: `MarkedHeading` and `MarkedBlockquote` keep escaped `@`
      apart in text that was unescaped at parse time; `table_is_drawn` and
      `figure_id_problem` are the one rule for what gets a number.
    - Second review: a `CrossReference` is made only for a reference that
      resolves, so nothing is joined back; `numbered_items` is the one list of
      numbered tables and figures for the parser and the renderer.
    - Fourth check: `CrossReference.joined_before`/`joined_after` and
      `reference_groups` give the runs as written, so a resolved reference
      changes nothing else (P6); `InferredText` marks an IB value read from a
      body paragraph with the references that resolved there.

Changelog (charts, E10):
    - Chart specifications carry the IB/consulting style keys (subtitle, note,
      highlight, accent series, reference lines, totals, start total, range
      bounds, right-axis format, overlap) and a series axis for bar_line.
    - `NumberedChart` (`id: fig-…`) is numbered as a figure by `numbered_items`.
"""

import re
from collections.abc import Iterator, Sequence
from dataclasses import dataclass, field, fields, is_dataclass
from enum import Enum, auto
from pathlib import Path
from typing import Any, Optional, Union

from input_safety import DEFAULT_LIMITS, InputLimits


class ElementType(Enum):
    """Types of markdown elements"""

    HEADING_1 = auto()
    HEADING_2 = auto()
    HEADING_3 = auto()
    HEADING_4 = auto()
    NUMBERED_HEADING = auto()  # **1. 제목** format
    PARAGRAPH = auto()
    BULLET_LIST = auto()
    NUMBERED_LIST = auto()
    TABLE = auto()
    BLOCKQUOTE = auto()
    IMAGE = auto()
    SEPARATOR = auto()
    EMPTY = auto()
    CODE_BLOCK = auto()
    # ── NEW (v3) ────────────────────────────────────────────────────────────
    LATEX_BLOCK = auto()  # $$ ... $$ (display math)
    LATEX_INLINE = auto()  # standalone inline math rendered as paragraph
    # ── NEW (v5) ────────────────────────────────────────────────────────────
    DIAGRAM = auto()  # ```diagram:type ... ``` code block
    CHART = auto()  # ```chart YAML with lossless code-panel fallback
    CONFIRMATION = auto()  # term-sheet ```confirmation``` block (customer sign-off box)


class TableType(Enum):
    """Types of tables for specialized rendering"""

    GENERIC = auto()
    FINANCIAL = auto()
    BEP_SENSITIVITY = auto()
    RISK_MATRIX = auto()
    UPSIDE_DOWNSIDE = auto()


# ═══════════════════════════════════════════════════════════════════════════════
# DATA MODELS
# ═══════════════════════════════════════════════════════════════════════════════


@dataclass
class TextRun:
    """A run of text with formatting"""

    text: str
    bold: bool = False
    italic: bool = False
    superscript: bool = False
    subscript: bool = False
    color_hex: str | None = None
    is_latex: bool = False  # NEW (v3): marks this run as inline LaTeX
    hyperlink: str | None = None
    footnote_id: int | None = None
    term_key: str | None = None  # set when the text is a substituted {{term}} value
    code: bool = False  # inline code span content (rendered monospace, without backticks)
    image: Optional["Image"] = None  # inline image (e.g. in a table cell); the text is empty


@dataclass
class CaptionNumber(TextRun):
    """The `표 1` at the start of a numbered caption, built at render time.

    `text` holds the label and number as displayed; the renderer writes the
    label, a `SEQ` field whose cached result is `number`, and a hidden bookmark
    around both.
    """

    label: str = ""
    number: int = 0
    bookmark: str = ""


@dataclass
class CrossReference(TextRun):
    """A `@tbl-…` / `@fig-…` that resolves to a numbered table or figure.

    The parser makes one only for a reference whose target is numbered and
    that stands where a Word field can go (`TextParser._read_references`);
    `text` is the `@…` as written and `target` the ID. The renderer writes it
    as a `REF` field. Text that is not such a reference keeps its run.

    The text around it keeps its run's formatting in runs of its own;
    `joined_before` and `joined_after` say that the run before or after it
    was cut from the same run. Whatever is decided from a run's text (number
    formatting above all) is decided on that run as written
    (`reference_groups`), so a reference changes nothing but its own text.
    """

    target: str = ""
    joined_before: bool = False
    joined_after: bool = False


@dataclass
class ScriptRun(TextRun):
    """Text that an inline HTML `<sup>`/`<sub>` pair raises or lowers.

    Made only by `TextParser._expand_html_scripts`; documents without such a
    pair keep plain `TextRun`s and their model snapshots. It renders like any
    superscript or subscript run, but it is never read as an IB legacy
    footnote marker (`x<sup>9</sup>` is an exponent), and a table `schedule`
    check reads its cell with the tags as written, so `10<sup>2</sup>` is
    never the amount 102.
    """


def reference_groups(runs: Sequence[TextRun]) -> list[range]:
    """Index ranges of `runs` that were one run before references were cut out.

    A run that held no resolvable reference is a range of its own. A run
    that held one is the range of its pieces and its `CrossReference` runs;
    joining their texts gives the run as written.

    Args:
        runs: Parsed runs.

    Returns:
        Consecutive ranges covering every index once, in order.
    """
    groups: list[range] = []
    start = 0
    for index in range(1, len(runs) + 1):
        previous = runs[index - 1]
        current = runs[index] if index < len(runs) else None
        # A piece keeps every format of its run; a neighbour that differs was never part of it.
        joined = (
            current is not None
            and (
                (isinstance(previous, CrossReference) and previous.joined_after)
                or (isinstance(current, CrossReference) and current.joined_before)
            )
            and all(
                getattr(previous, name) == getattr(current, name)
                for name in TEXT_RUN_FIELDS
                if name != "text"
            )
        )
        if not joined:
            groups.append(range(start, index))
            start = index
    return groups


TEXT_RUN_FIELDS = tuple(item.name for item in fields(TextRun))


@dataclass
class LaTeXEquation:
    """A LaTeX equation element (NEW v3)"""

    expression: str
    is_block: bool = True  # True = display ($$), False = inline ($)


@dataclass
class CodeBlock:
    """A fenced code block element."""

    code: str
    language: str = ""
    is_ascii_art: bool = False

    _BOX_CHARS = set("┌┐└┘│─├┤┬┴┼╔╗╚╝║═╠╣╦╩╬→←↑↓▶◀▲▼►◄─━")

    @staticmethod
    def detect_ascii_art(text: str, threshold: int = 20) -> bool:
        """Return True if text contains enough box-drawing characters."""
        count = sum(1 for ch in text if ch in CodeBlock._BOX_CHARS)
        return count >= threshold


@dataclass
class ConfirmationBlock:
    """An empty term-sheet confirmation fence with its complete source."""

    source: str


@dataclass
class DiagramBox:
    """A box in a flow diagram."""

    id: str
    label: str
    pos: list[float] = field(default_factory=lambda: [0, 0])
    style: str = "default"


@dataclass
class ChartSeries:
    """One named sequence of chart values, in the supplied units."""

    name: str
    values: list[float]
    # bar_line only: "right" draws the series as a line on the right axis.
    axis: str = "left"


@dataclass
class ChartReferenceLine:
    """A named reference value drawn across a line or range chart."""

    name: str
    value: float


@dataclass
class ChartSpec:
    """Validated chart data; waterfall values are deltas from zero.

    The fields after `number_format` came with the IB/consulting chart style
    (E10); a chart that leaves them at their defaults and uses one of the
    first three types can still be drawn in the classic style.
    """

    chart_type: str
    title: str | None
    labels: list[str]
    series: list[ChartSeries]
    y_label: str | None = None
    source: str | None = None
    total_label: str | None = None
    unit: str | None = None
    number_format: str | None = None
    subtitle: str | None = None
    note: str | None = None
    highlight: list[str] = field(default_factory=list)
    accent_series: str | None = None
    reference_lines: list[ChartReferenceLine] = field(default_factory=list)
    totals: bool = False
    start_total: bool = False
    low: list[float] = field(default_factory=list)
    high: list[float] = field(default_factory=list)
    right_number_format: str | None = None
    show_overlap: bool = False


@dataclass
class Chart:
    """Chart fence with its source and any deferred validation diagnostic.

    Parsing recognizes charts independently of rendering policy. Disabled charts
    always use the original code panel, including invalid specifications.
    """

    code: str
    spec: ChartSpec | None = None
    error: str | None = None
    label: str = "Chart"


@dataclass
class NumberedChart(Chart):
    """A chart whose spec has `id: fig-…`; numbered as a figure in its title line.

    Only a valid specification makes one; the chart's title is the caption.
    """

    ref_id: str = ""


@dataclass
class DiagramArrow:
    """An arrow connecting two boxes in a flow diagram."""

    from_id: str
    to_id: str
    label: str = ""
    style: str = "solid"


@dataclass
class Diagram:
    """A flow diagram element parsed from ```diagram:flow code blocks."""

    diagram_type: str = "flow"
    title: str = ""
    boxes: list[DiagramBox] = field(default_factory=list)
    arrows: list[DiagramArrow] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)


@dataclass
class TableCell:
    """A cell in a table"""

    content: str
    runs: list[TextRun] = field(default_factory=list)
    alignment: str = "left"  # left, center, right
    is_header: bool = False
    is_numeric: bool = False
    is_negative: bool = False
    is_base_case: bool = False
    risk_level: str | None = None  # high, medium, low
    merge: str | None = None  # resolved span marker: "up" (^^) or "left" (<<)
    literal: bool = False  # runs are final (built from HTML): the text is never a span marker


@dataclass
class TableRow:
    """A row in a table"""

    cells: list[TableCell] = field(default_factory=list)
    is_header: bool = False


@dataclass
class Table:
    """A parsed table"""

    rows: list[TableRow] = field(default_factory=list)
    table_type: TableType = TableType.GENERIC
    col_count: int = 0
    alignments: list[str] = field(default_factory=list)
    column_types: list[str] = field(default_factory=list)
    caption: str = ""
    unit: str = ""
    source: str = ""
    as_of: str = ""
    landscape: bool = False
    warnings: list[str] = field(default_factory=list)
    spans: bool | None = None  # table spec `spans`; None inherits the profile default
    label_columns: int | None = None  # shaded leading label columns (term-sheet layout)
    note: str = ""  # table spec `note`: short right-aligned text below the table
    header_rows: int = 1  # leading rows drawn and repeated as the header (spec `header_rows`)
    # One-based body rows from table specs `total_rows` / `subtotal_rows`; never inferred.
    total_rows: list[int] = field(default_factory=list)
    subtotal_rows: list[int] = field(default_factory=list)
    negative: str | None = None  # table spec `negative`: paren, minus or triangle; None keeps red
    schedule: dict[str, Any] | None = None  # validated table spec `schedule` (repayment checks)


@dataclass
class NumberedTable(Table):
    """A table whose specification gives a reference ID (`tables[].id`).

    A subclass rather than a field, so tables without an ID keep their model
    exactly as before.
    """

    ref_id: str = ""


@dataclass
class Heading:
    """A heading element"""

    level: int
    text: str
    is_numbered: bool = False
    runs: list[TextRun] = field(default_factory=list)  # set only when terms are substituted


@dataclass
class MarkedHeading(Heading):
    """A heading whose `text` was unescaped at parse time and held an escaped `@`.

    `escaped_ats` are the offsets in `text` of each `@` that was escaped in the
    Markdown (`TextParser.escaped_ats`), so a `\\@tbl-…` is never read as a
    reference.
    """

    escaped_ats: tuple[int, ...] = ()


@dataclass
class TagMarkedHeading(MarkedHeading):
    """A heading unescaped at parse time whose text holds an escaped script tag.

    `escaped_tags` are the offsets in `text` of each `<` that begins a
    `<sup>`/`<sub>` tag and was escaped in the Markdown
    (`TextParser.escaped_script_tags`). Renderers escape them again before
    they parse the text (`TextParser.restore_escaped_tags`), so `\\<sup>2</sup>`
    stays text, as it does in every other heading.
    """

    escaped_tags: tuple[int, ...] = ()


@dataclass
class Paragraph:
    """A paragraph element"""

    text: str
    runs: list[TextRun] = field(default_factory=list)
    has_inline_latex: bool = False  # NEW (v3)


@dataclass
class ListItem:
    """A list item"""

    text: str
    runs: list[TextRun] = field(default_factory=list)
    indent_level: int = 0


@dataclass
class BulletList:
    """A bullet list"""

    items: list[ListItem] = field(default_factory=list)


@dataclass
class NumberedList:
    """A numbered list"""

    items: list[ListItem] = field(default_factory=list)


@dataclass
class Blockquote:
    """A blockquote (callout)"""

    text: str
    title: str = "KEY INSIGHT"
    runs: list[TextRun] = field(default_factory=list)  # set only when terms are substituted


@dataclass
class MarkedBlockquote(Blockquote):
    """A callout whose source held an escaped `@` (see `MarkedHeading`)."""

    escaped_ats: tuple[int, ...] = ()


@dataclass
class Image:
    """An image reference — supports file paths and Base64 (v3)"""

    alt_text: str
    path: str
    base64_data: str | None = None  # NEW (v3): Base64-encoded image data
    mime_type: str = "image/png"  # NEW (v3): MIME type for Base64


@dataclass
class Figure(Image):
    """An image line with a reference ID (`![설명](파일){#fig-…}`), numbered in its caption."""

    ref_id: str = ""


# ═══════════════════════════════════════════════════════════════════════════════
# CAPTION NUMBERS AND REFERENCE IDS
# ═══════════════════════════════════════════════════════════════════════════════

# Word's caption labels, the same in every profile (owner decision 2026-11-14).
CAPTION_LABELS = {"tbl": "표", "fig": "그림"}
# Lowercase ASCII words joined by hyphens: the ID maps one-to-one onto a Word
# bookmark name (`-` becomes `_`), and a Korean particle may follow it directly.
REFERENCE_ID_RE = re.compile(r"(tbl|fig)-[a-z0-9]+(?:-[a-z0-9]+)*")
# Word allows 40 characters in a bookmark name; `_Ref_` takes five.
REFERENCE_ID_MAX_LENGTH = 35


def reference_id_problem(ref_id: str, kind: str) -> str | None:
    """Explain why `ref_id` cannot name a table or figure, or return None.

    Args:
        ref_id: The ID as written, without `#` or `@`.
        kind: `tbl` for a table, `fig` for a figure.

    Returns:
        A diagnostic sentence, or None for a usable ID.
    """
    match = REFERENCE_ID_RE.fullmatch(ref_id)
    if match is None or match.group(1) != kind:
        return (
            f"{ref_id!r} is not a {'table' if kind == 'tbl' else 'figure'} id: write {kind}- "
            "followed by lowercase letters and digits, words joined by hyphens"
        )
    if len(ref_id) > REFERENCE_ID_MAX_LENGTH:
        return f"{ref_id!r} is longer than {REFERENCE_ID_MAX_LENGTH} characters"
    return None


def caption_bookmark_name(ref_id: str) -> str:
    """Return the hidden Word bookmark around a caption's label and number."""
    return "_Ref_" + ref_id.replace("-", "_")


def figure_id_problem(ref_id: str, path: str, description: str) -> str | None:
    """Explain why an image with `{#ref_id}` cannot be a numbered figure, or None.

    Args:
        ref_id: The ID as written after `#`.
        path: The image destination.
        description: The image description (alt text).

    Returns:
        A diagnostic starting with the ID, or None when the image can be numbered.
    """
    problem = reference_id_problem(ref_id, "fig")
    if problem is None and path.startswith("data:"):
        problem = f"{ref_id!r} is on an embedded image; figure ids need an image file"
    if problem is None and not description.strip():
        problem = f"{ref_id!r} needs an image description: its number is written before it"
    return problem


def table_is_drawn(table: "Table") -> bool:
    """Whether the renderer draws `table` (and so whether its caption gets a number)."""
    return bool(table.rows) and table.col_count > 0


def numbered_items(
    elements: Sequence["Element"],
    charts_drawn: bool = True,
) -> Iterator[tuple["NumberedTable | Figure | NumberedChart", str, str | None]]:
    """Each table, figure and chart with a reference ID, in document order.

    The parser takes the IDs that resolve from here and the renderer numbers
    the same items, so both agree on what a reference can point to. A chart
    is a figure (`SEQ 그림`) captioned by its title. Whether charts are drawn
    is a render option; a chart that is not drawn is skipped altogether: it
    is a code panel, so its ID is neither numbered nor checked and no
    reference resolves to it (principle V3). The parser reads a document
    both ways when the two differ (`fold_chart_reading`).

    Args:
        elements: Document elements.
        charts_drawn: Charts are rendered as pictures (not code panels).

    Yields:
        The table, figure or chart, its kind (`tbl` or `fig`) and why it gets
        no number (None when it is numbered).
    """
    for element in elements:
        content = element.content
        if element.element_type == ElementType.TABLE and isinstance(content, NumberedTable):
            kind, caption = "tbl", content.caption
        elif element.element_type == ElementType.IMAGE and isinstance(content, Figure):
            kind, caption = "fig", content.alt_text
        elif element.element_type == ElementType.CHART and isinstance(content, NumberedChart):
            if not charts_drawn:
                continue
            kind = "fig"
            caption = (content.spec.title or "") if content.spec is not None else ""
        else:
            continue
        problem = reference_id_problem(content.ref_id, kind)
        if problem is None and not caption.strip():
            problem = f"{content.ref_id!r} has no caption to number"
        if problem is None and isinstance(content, NumberedTable) and not table_is_drawn(content):
            # The renderer skips a table without rows or columns, so it gets
            # no number and references to it have no target.
            problem = f"{content.ref_id!r} is on a table with no columns, which is not drawn"
        yield content, kind, problem


def numbered_targets(elements: Sequence["Element"], charts_drawn: bool = True) -> frozenset[str]:
    """IDs that a reference can resolve to: those of numbered tables and figures.

    Args:
        elements: Document elements.
        charts_drawn: Charts are rendered as pictures; otherwise no chart ID
            is a target.
    """
    return frozenset(
        item.ref_id
        for item, _, problem in numbered_items(elements, charts_drawn)
        if problem is None
    )


def model_images(elements: Sequence["Element"]) -> list["Image"]:
    """Every image of the elements in document order, wherever it stands.

    An image element, and an image run of a paragraph, heading, list item,
    callout or table cell, are all found; each object once.

    Args:
        elements: The document's elements.

    Returns:
        The images.
    """
    found: list[Image] = []
    seen: set[int] = set()
    pending: list[object] = list(reversed(elements))
    while pending:
        item = pending.pop()
        if isinstance(item, (str, bytes, int, float, Enum)) or item is None or id(item) in seen:
            continue
        seen.add(id(item))
        if isinstance(item, Image):
            found.append(item)
            continue
        if is_dataclass(item) and not isinstance(item, type):
            children = [getattr(item, name.name) for name in fields(item)]
        elif isinstance(item, dict):
            children = list(item.values())
        elif isinstance(item, (list, tuple)):
            children = list(item)
        else:
            continue
        pending.extend(reversed(children))
    return found


# ─────────────────────────────────────────────────────────────────────────────
# Union type for Element.content
# ─────────────────────────────────────────────────────────────────────────────
ElementContent = Union[
    Heading,
    Paragraph,
    Table,
    ListItem,
    tuple[str, ListItem],  # numbered list: (number, ListItem)
    Blockquote,
    Image,
    CodeBlock,
    ConfirmationBlock,
    Chart,
    LaTeXEquation,  # NEW (v3)
    "Diagram",  # NEW (v5)
    None,
]


@dataclass
class Element:
    """A generic document element"""

    element_type: ElementType
    content: ElementContent
    raw_text: str = ""
    inferred_subtitle: bool = False  # Render in the body unless used on an IB cover.


@dataclass
class Section:
    """A document section"""

    heading: Heading | None = None
    elements: list[Element] = field(default_factory=list)


@dataclass
class Footnote:
    """A footnote reference"""

    number: int
    text: str


class DefaultTitle(str):
    """A profile's stand-in title, not one the document gave.

    Any title read from frontmatter or the body is a plain `str`, even when its
    text equals the stand-in, so a renderer can tell the two apart.
    """


class DefaultIdentity(str):
    """Legacy parser default, never a supplied institution or byline."""


class InferredText(str):
    """A metadata value an IB profile read from a leading body paragraph.

    The parser judged that paragraph where it stands: escapes, code, math
    and term values in it are not references, and a reference that does not
    resolve there was already reported. `references` holds the ones that
    resolve in the body (as written); where the value is shown it cannot hold
    a field, so the renderer reports these instead of reading the plain text
    again. Its text is the value exactly as before; a plain `str` is a value
    the document gave in frontmatter.
    """

    references: tuple[str, ...] = ()

    @classmethod
    def read(cls, text: str, references: tuple[str, ...] = ()) -> "InferredText":
        """The value `text`, holding the given resolvable references."""
        value = cls(text)
        value.references = references
        return value


@dataclass
class DocumentMetadata:
    """Document metadata from frontmatter"""

    title: str = DefaultTitle("IB Report")
    subtitle: str = ""
    company: str = DefaultIdentity("Korea Development Bank")
    ticker: str = ""
    sector: str = "SECTOR"
    analyst: str = DefaultIdentity("DCM Team 1")
    extra: dict[str, Any] = field(default_factory=dict)
    profile: str = "ib-report"
    # Parsed runs for title/subtitle/date when terms are substituted; empty otherwise.
    display_runs: dict[str, list[TextRun]] = field(default_factory=dict)


@dataclass
class DocumentModel:
    """The complete parsed document"""

    metadata: DocumentMetadata = field(default_factory=DocumentMetadata)
    sections: list[Section] = field(default_factory=list)
    elements: list[Element] = field(default_factory=list)
    footnotes: dict[int, str] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    # None means a hand-built model; parsed models retain their parsing policy.
    parsed_profile: str | None = None
    # Folder of the source file; None for text or stream input. Relative link
    # targets refer to it until a save rebases them on the output folder.
    source_dir: Path | None = None
    # Trusted caller context, deliberately separate from frontmatter metadata.
    asset_roots: tuple[Path, ...] = ()
    limits: InputLimits = DEFAULT_LIMITS


# ── chart setting (principle V3) ─────────────────────────────────────────────
#
# With charts off a chart block is a code block in every respect: its `id`
# names nothing, so a `@fig-…` written for it is read exactly as in a document
# without that chart. Whether charts are drawn is settled only at render time
# (frontmatter, CLI or API), so when the two readings differ the parser reads
# the document both ways. The contract (fifth independent review, 2026-11-15;
# it replaces the part-by-part exchange of the fourth):
#
# - G1. The record (the parser's setting X, the model read for the other
#   setting, a copy of the model as parsed) is kept on the model object alone,
#   in a plain attribute. Elements and metadata carry nothing. Two readings
#   that are equal leave no record. It is not a dataclass field: a document
#   without a chart ID has none, and the pinned model of every sample is
#   unchanged. `copy.deepcopy` and pickle keep it; `dataclasses.replace`
#   makes a model without it, like one built by hand.
# - G2. A render with setting Y == X, or of a model without a record, draws
#   the model it is given.
# - G3. With Y != X and the model equal in value to its copy as parsed
#   (dataclass `==`, diagnostics included; identity is not looked at), the
#   render draws the other reading, whole.
# - G4. With Y != X and the model changed since parsing, the render draws the
#   model it is given and reports it, once for the document: its references
#   to chart IDs were read for the other setting. Strict mode rejects. The
#   report does not depend on what was changed.
#
# A caller who overrides the chart setting passes the same setting to the
# parser, as with the profile. A NaN is not equal to itself, but a model as
# parsed and its copy share the one number object, which a list or dict
# comparison takes for equal: such a model counts as parsed (G3). After
# pickling the two hold separate NaNs, the model compares unequal to its copy
# and takes G4. Either way nothing is silent.

_PENDING = "_chart_reading_pending"
_SETTING = "_chart_setting"


def pair_chart_readings(
    model: "DocumentModel",
    other: "DocumentModel",
    drawn: bool,
    own_only: Sequence[str],
    other_only: Sequence[str],
) -> None:
    """Hold the other reading of `model` until `fold_chart_reading`.

    Args:
        model: The document read for the parser's own chart setting.
        other: The same document read for the opposite setting.
        drawn: The parser's setting: charts are drawn (their IDs are targets).
        own_only: Diagnostics only `model` has.
        other_only: Diagnostics only `other` has.
    """
    setattr(model, _PENDING, (other, drawn, tuple(own_only), tuple(other_only)))


def pending_chart_reading(model: "DocumentModel") -> "DocumentModel | None":
    """The other reading not yet folded into `model` (it needs the same finishing)."""
    pending = getattr(model, _PENDING, None)
    return None if pending is None else pending[0]


def fold_chart_reading(model: "DocumentModel") -> None:
    """Keep the other reading of `model` in one record on the model (G1).

    Two readings that are equal leave no record.
    """
    from copy import deepcopy

    pending = model.__dict__.pop(_PENDING, None)
    if pending is None:
        return
    other, drawn, own_only, other_only = pending
    if model == other and not own_only and not other_only:
        return
    parsed = deepcopy(model)  # before the record is set: the copy has none
    setattr(
        model,
        _SETTING,
        {
            "drawn": drawn,
            "other": other,
            "parsed": parsed,
            "own_only": own_only,
            "other_only": other_only,
        },
    )


def chart_setting_reading(
    model: "DocumentModel", charts_drawn: bool
) -> "tuple[DocumentModel, list[str], str | None]":
    """The model a render with `charts_drawn` draws (G2 to G4). `model` is not changed.

    Args:
        model: The model the render was given.
        charts_drawn: The render's setting.

    Returns:
        The model to draw (the given one, or the other reading), the parser
        diagnostics of that reading still to be logged, and the report of a
        model changed after parsing (None without one).
    """
    record = getattr(model, _SETTING, None)
    if record is None:
        return model, [], None
    if record["drawn"] == charts_drawn:
        return model, list(record["own_only"]), None
    if model == record["parsed"]:
        return record["other"], list(record["other_only"]), None
    read, now = ("on", "off") if record["drawn"] else ("off", "on")
    return (
        model,
        list(record["own_only"]),
        f"The document was changed after it was parsed with charts {read}; this render has "
        f"charts {now}, so references to chart IDs are drawn as parsed. Parse it again with "
        f"charts={charts_drawn}",
    )


def copy_without_chart_record(model: "DocumentModel") -> "DocumentModel":
    """A deep copy of `model` for one render, without its record of the other reading."""
    from copy import deepcopy

    record = getattr(model, _SETTING, None)
    # The memo answers for the record, so that it is not copied with the model.
    copy = deepcopy(model, {id(record): None} if record is not None else {})
    copy.__dict__.pop(_SETTING, None)
    return copy


# ═══════════════════════════════════════════════════════════════════════════════
# PARSERS
# ═══════════════════════════════════════════════════════════════════════════════
