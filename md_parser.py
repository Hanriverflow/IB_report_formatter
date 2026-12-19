"""
MD Parser Module for IB Style Word Report Converter
Handles parsing of Markdown files including frontmatter, elements, tables,
LaTeX equations, Base64 images, and footnotes.

Changelog (ordinary Markdown in a report):
    - FIXED: In the IB profiles a short numbered line that stands in a list
      (indented, beside another numbered item, or continuing a loose list's
      numbers) is a list item; only a lone line is still a heading.
    - FIXED: A bare `>` inside a callout breaks the line instead of ending the
      box, and a quote line that starts a list item starts on a new line.

Changelog (list marker hang):
    - FIXED: A list marker followed only by whitespace or HTML anchors (`1.   `,
      `-  `, `- <a id="x"></a>`) is text, as `1. ` and `- ` already were; it
      used to stop the parser from ever finishing.
    - FIXED: A table or quote line led by HTML anchors reads as the same line
      without them (`_anchor_led_line`): the leading anchors are dropped, the
      rest stays as written, and after a table or quote it continues that
      block, as without the anchors. It used to repeat forever.
    - NEW: `_parse_elements` raises instead of looping when a pass consumes no line.

Changelog (captions):
    - NEW: `![설명](파일){#fig-…}` is a numbered figure; an unusable `{#…}` ending
      keeps the line as text and is reported by the renderer wherever it stands.
    - Callouts and numbered headings, unescaped here, keep escaped `@` apart.
    - Second review: a document that may hold references is parsed a second
      time once its numbered tables and figures are known, so only resolvable
      references split runs; title, subtitle, date, image descriptions and
      footnotes are checked as text that cannot hold a field.

Changelog (property-test regressions):
    - Use documented rejections for malformed declared YAML and invalid footnote IDs.
    - Diagnose XML-incompatible input before strict rendering reaches metadata.

Changelog (term variables):
    - NEW: `terms:` frontmatter values substituted for `{{key}}` as value runs
      (paragraphs, lists, cells, headings, quotes, title/subtitle/date); code,
      inline math, `\\{{` escapes and link destinations stay literal.
    - NEW: Undefined keys and malformed references become model warnings.

Changelog (table structure):
    - NEW: `Table.header_rows` (table spec `header_rows`); HTML tables keep the
      rows their header spans cover as header rows instead of joining them.

Changelog (input loss found on a converted term sheet):
    - FIXED: `*`/`_` emphasis needs flanking delimiters, so `2 * 3 * 4` and
      spaced note markers keep their asterisks.
    - NEW: Inline images in text and table cells (`TextRun.image`), protected
      as one unit before math, links, emphasis and term substitution.
    - NEW: HTML `<table>` blocks built directly as runs (spans, block breaks,
      nested formatting, links, images, terms, nested tables) and standalone
      `<img>` lines; unclosed tables and unplaceable text warn.

Changelog (memo rendering):
    - NEW: Inline code spans become literal `code` runs without their backticks.
    - NEW: Local file links (angle brackets, drive or ./ paths, document
      extensions) become hyperlinks; paths inside the file's folder are relative.

Changelog (2026-09-29):
    - FIXED: Preserve escaped inline syntax and non-reference body content.
    - FIXED: Share fence boundaries and normalize Markdown block input.
    - FIXED: Retain inferred IB subtitle headings and separate header metadata lines.
    - NEW: Validate table span groups and preserve term-sheet confirmation fences.
    - NEW: Resolve file-relative house paths without opening house files while parsing.

Changelog (v3):
    - NEW: LaTeX block equation parsing ($$ ... $$, multi-line)
    - NEW: LaTeX inline equation detection within paragraphs ($ ... $)
    - NEW: ElementType.LATEX_BLOCK / LATEX_INLINE
    - NEW: LaTeXEquation dataclass
    - NEW: Base64 embedded image parsing (data:image/... URI)
    - NEW: Image.base64_data / Image.mime_type fields
    - NEW: Paragraph.has_inline_latex flag
    - ENHANCED: TextRun with is_latex flag for inline math
    - ENHANCED: Encoding detection with charset_normalizer fallback
    - ENHANCED: Table column truncation warning (no silent data loss)
    - FIXED: heading level mapping (## → level=2, ### → level=3, #### → level=4)
    - FIXED: numbered list consuming heading-like lines
    - FIXED: multi-line blockquote merging
    - FIXED: skip_references flag logic
    - OPTIMIZED: cleanup_text with compiled regex
    - OPTIMIZED: table column count normalization (pad short rows)

Dependencies:
    Required: pyyaml
    Optional: charset-normalizer (better encoding detection)
"""

import logging
import re
from collections.abc import Callable, Sequence
from contextvars import ContextVar
from dataclasses import replace
from pathlib import Path
from re import Match
from typing import (
    BinaryIO,
    cast,
)

from chart_renderer import ChartSpecError, parse_chart
from chart_renderer import parse_chart_spec as parse_chart_spec
from document_model import (
    Blockquote as Blockquote,
)
from document_model import (
    BulletList as BulletList,
)
from document_model import Chart as Chart
from document_model import (
    CodeBlock as CodeBlock,
)
from document_model import ConfirmationBlock as ConfirmationBlock
from document_model import (
    CrossReference,
    DefaultTitle,
    Figure,
    MarkedBlockquote,
    MarkedHeading,
    ScriptRun,
    TagMarkedHeading,
    figure_id_problem,
    fold_chart_reading,
    numbered_items,
    numbered_targets,
    pair_chart_readings,
    pending_chart_reading,
)
from document_model import (
    Diagram as Diagram,
)
from document_model import (
    DiagramArrow as DiagramArrow,
)
from document_model import (
    DiagramBox as DiagramBox,
)
from document_model import (
    DocumentMetadata as DocumentMetadata,
)
from document_model import (
    DocumentModel as DocumentModel,
)
from document_model import (
    Element as Element,
)
from document_model import (
    ElementContent as ElementContent,
)

# ═══════════════════════════════════════════════════════════════════════════════
# ENUMS
# ═══════════════════════════════════════════════════════════════════════════════
from document_model import (
    ElementType as ElementType,
)
from document_model import (
    Footnote as Footnote,
)
from document_model import (
    Heading as Heading,
)
from document_model import (
    Image as Image,
)
from document_model import (
    LaTeXEquation as LaTeXEquation,
)
from document_model import (
    ListItem as ListItem,
)
from document_model import NumberedChart as NumberedChart
from document_model import (
    NumberedList as NumberedList,
)
from document_model import (
    Paragraph as Paragraph,
)
from document_model import (
    Section as Section,
)
from document_model import (
    Table as Table,
)
from document_model import (
    TableCell as TableCell,
)
from document_model import (
    TableRow as TableRow,
)
from document_model import (
    TableType as TableType,
)
from document_model import (
    TextRun as TextRun,
)
from document_profiles import (
    apply_table_specs,
    check_schedules,
    document_status,
    get_profile,
    validate_term_sheet_metadata,
)
from input_safety import (
    DEFAULT_LIMITS,
    InputLimits,
    RejectionCode,
    StrictValidationError,
    document_validation,
    load_yaml,
    read_input_file,
    read_input_stream,
    resolve_asset_roots,
    validate_xml_strings,
)
from md_parse_blocks import Base64ImageParser as Base64ImageParser
from md_parse_blocks import FenceScanner as FenceScanner
from md_parse_blocks import FootnoteParser as FootnoteParser
from md_parse_blocks import LaTeXParser as LaTeXParser
from md_parse_frontmatter import FrontmatterParser as FrontmatterParser
from md_parse_frontmatter import _extract_leading_metadata_pair as _extract_leading_metadata_pair
from md_parse_frontmatter import _infer_company_from_title as _infer_company_from_title
from md_parse_frontmatter import _infer_metadata_from_elements as _infer_metadata_from_elements
from md_parse_html_tables import HtmlTableParser as HtmlTableParser
from md_parse_html_tables import _html_image as _html_image
from md_parse_html_tables import _HtmlCell as _HtmlCell
from md_parse_html_tables import _HtmlTableReader as _HtmlTableReader
from md_parse_tables import TableParser as TableParser
from md_parse_tables import TableSpanResolver as TableSpanResolver
from md_parse_text import _DRIVE_PATH_RE as _DRIVE_PATH_RE
from md_parse_text import _URI_DRIVE_PATH_RE as _URI_DRIVE_PATH_RE
from md_parse_text import _URI_SCHEME_RE as _URI_SCHEME_RE
from md_parse_text import ReferenceScope as ReferenceScope
from md_parse_text import TextParser as TextParser
from md_parse_text import _document_int as _document_int
from md_parse_text import _parse_term_runs as _parse_term_runs
from md_parse_text import _rebase_link_target as _rebase_link_target
from md_parse_text import _substitute_text as _substitute_text
from md_parse_text import file_uri as file_uri
from md_parse_text import rebase_link_target as rebase_link_target
from numeric_checks import evaluate_checks, parse_checks
from term_variables import (
    TermResolver,
    TokenMap,
    restore_terms,
    split_term_runs,
    validate_terms,
)

logger = logging.getLogger(__name__)


# ═══════════════════════════════════════════════════════════════════════════════
# MARKDOWN PARSER (MAIN)
# ═══════════════════════════════════════════════════════════════════════════════


class MarkdownParser:
    """Main parser for markdown documents"""

    # True while a document is read a second way only to keep that reading (see
    # `_parse_content`): what the parser logs was already logged, so the log
    # filter registered below the class drops its records.
    _SILENT_READING: ContextVar[bool] = ContextVar("md_parser_silent_reading", default=False)

    # ── Heading patterns ────────────────────────────────────────────────────
    H1_PATTERN = re.compile(r"^#\s+(.+)$")
    H2_PATTERN = re.compile(r"^##\s+(.+)$")
    H3_PATTERN = re.compile(r"^###\s+(.+)$")
    H4_PATTERN = re.compile(r"^####\s+(.+)$")
    # Levels 5 and 6 have no style of their own; they render as the deepest styled level.
    DEEP_HEADING_PATTERN = re.compile(r"^#{5,6}\s+(.+)$")

    # Numbered heading pattern: **1. Title** or **1\. Title**
    NUMBERED_HEADING_PATTERN = re.compile(r"^\*\*\d+(\.|\\.)")

    # ── List patterns ───────────────────────────────────────────────────────
    BULLET_PATTERN = re.compile(r"^([ \t]*)[-*+]\s+(.+)$")
    NUMBERED_LIST_PATTERN = re.compile(r"^([ \t]*)(\d+)\.\s+(.+)$")

    # Heuristic: numbered line that looks like a section heading
    _NUMBERED_HEADING_HEURISTIC = re.compile(r"^(\d{1,2})\.\s+([가-힣A-Za-z][\w\s가-힣]{0,40})$")

    # ── Other patterns ──────────────────────────────────────────────────────
    BLOCKQUOTE_PATTERN = re.compile(r"^>\s+(.+)$")
    IMAGE_PATTERN = re.compile(
        r"^!\[(.*?)\]\(\s*(?:<([^>\n]+)>|([^\s]+?))"
        r"(?:\s+(?:\"[^\"\n]*\"|'[^'\n]*'))?\s*\)$"
    )
    # The `{#…}` ending of a figure line; IMAGE_PATTERN then reads what precedes it.
    _FIGURE_ID_RE = re.compile(r"\{#([^{}\s]*)\}$")
    TABLE_START_PATTERN = re.compile(r"^\|")
    _HTML_IMAGE_LINE_RE = re.compile(r"^<img\b[^<>]*>$", re.IGNORECASE)
    SEPARATOR_PATTERN = re.compile(r"^(---|## ---)$")
    _QUOTE_LABELS = r"시사점|참고|주의|결론|요약|핵심|KEY INSIGHT|NOTE|WARNING"
    # A callout label on the unescaped first line, and the same label as written.
    _QUOTE_LABEL_RE = re.compile(rf"^\[({_QUOTE_LABELS})\]\s*(.*)", re.IGNORECASE)
    _QUOTE_SOURCE_LABEL_RE = re.compile(rf"^\\?\[({_QUOTE_LABELS})\\?\]\s*(.*)", re.IGNORECASE)
    # What `TextParser.cleanup_text` rewrites: escapes and HTML breaks.
    _QUOTE_REREAD_RE = re.compile(r"\\|<br\s*/?>", re.IGNORECASE)

    # Reference section keywords
    _REFERENCE_KEYWORDS = frozenset(
        [
            "works cited",
            "references",
            "sources",
            "citations",
            "참고문헌",
            "출처",
        ]
    )

    _HTML_BREAK_RE = re.compile(r"(?<!\\)<br\s*/?>\s*$", re.IGNORECASE)
    _HTML_ANCHOR_RE = re.compile(
        r"<a\b[^>]*\bid\s*=\s*(['\"]).*?\1[^>]*>\s*</a>",
        re.IGNORECASE,
    )
    # HTML anchors (and the whitespace around them) before a line's first other
    # character; the same anchor pattern as `_HTML_ANCHOR_RE`.
    _LEADING_ANCHORS_RE = re.compile(
        r"^(?:\s*<a\b[^>]*\bid\s*=\s*(['\"]).*?\1[^>]*>\s*</a>)+\s*",
        re.IGNORECASE,
    )
    # A quote line read without its leading anchors; anchors right after `>`
    # may stand where the space would be (`><a id="x"></a> 인용`).
    _ANCHORED_QUOTE_RE = re.compile(r"^>\s*(.+)$")
    _MULTISPACE_RE = re.compile(r"[ \t]{2,}")
    _INVALID_XML_CHAR_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
    _OPEN_PAREN_SPACE_RE = re.compile(r"\(\s+")
    _CLOSE_PAREN_SPACE_RE = re.compile(r"\s+\)")

    _EXT_FOOTNOTE_DEF_RE = re.compile(r"^\[\^(\d+)\]:\s*(.+)$")
    _SETEXT_H1_RE = re.compile(r"^=+\s*$")
    _LINK_DEFINITION_RE = re.compile(
        r"^[ \t]*\[(?!\^)([^\]\n]+)\]:[ \t]*(?:<([^>\n]+)>|(\S+))"
        r"(?:[ \t]+(?:\"[^\"\n]*\"|'[^'\n]*'))?[ \t]*$",
        re.MULTILINE,
    )
    _REFERENCE_LINK_RE = re.compile(r"(?<!!)(?<!\\)\[(?!\^)([^\]\n]+)\](?:\[([^\]\n]*)\])?(?!\()")
    _REFERENCE_LABEL_SPACE_RE = re.compile(r"\s+")

    def __init__(
        self,
        preserve_trailing_double_space_break: bool = False,
        profile: str | None = None,
        base_dir: Path | None = None,
        asset_roots: Sequence[str | Path] = (),
        limits: InputLimits = DEFAULT_LIMITS,
        charts: bool | None = None,
    ):
        """
        Initialize parser behavior flags.

        Args:
            preserve_trailing_double_space_break:
                When True, treat markdown trailing 2+ spaces as hard line breaks.
                Default False to avoid accidental Shift+Enter artifacts from noisy input.
            profile: Explicit profile override.
            base_dir: Base for relative destinations; does not itself grant asset access.
            asset_roots: Operator-supplied folders carried to rendering. Text has no default.
            limits: Immutable caller policy carried to rendering; text size uses UTF-8.
            charts: The caller's `charts` override, as given to the renderer;
                None follows the frontmatter. It only chooses which reading of
                a document with chart IDs is returned (the renderer takes the
                reading for its own setting either way).
        """
        self.preserve_trailing_double_space_break = preserve_trailing_double_space_break
        self.profile = profile
        self.charts = charts
        # Folder of the source file: relative link paths are resolved against it
        # when the document is saved (see `rebase_local_links`).
        self.base_dir = base_dir
        self.asset_roots = resolve_asset_roots(asset_roots)
        self.limits = limits
        self._financial_rules = True
        self._term_sheet = False
        self._parse_warnings: list[str] = []
        # Per-parse `terms:` state; None keeps `{{...}}` ordinary text.
        self._terms: TermResolver | None = None
        # Term runs of a heading whose references resolve, read without them,
        # for the title when that heading becomes it.
        self._title_runs: dict[int, list[TextRun]] = {}
        # The text of a heading with term values, as written (values as tokens),
        # and the offsets there of its escaped `@`: the title is judged on it.
        self._title_sources: dict[int, tuple[str, tuple[int, ...]]] = {}

    def parse(self, content: str) -> DocumentModel:
        """
        Parse markdown content into a DocumentModel.

        Args:
            content: The full markdown content

        Returns:
            A DocumentModel with all parsed elements
        """
        self.limits.check(RejectionCode.LIMIT_INPUT_BYTES, len(content.encode("utf-8")))
        model = self._parse_content(content)
        fold_chart_reading(model)
        return model

    def _parse_content(
        self, content: str, infer_metadata: bool = False, frontmatter_present: bool = False
    ) -> DocumentModel:
        """Parse text after the public text/file/stream boundary checked original bytes.

        Every document is parsed in a reference scope in which no reference
        resolves yet, so the recognizer reads exactly the text the parser
        produces (emphasis removed, HTML entities and YAML escapes decoded); no
        test on the raw Markdown decides whether it runs. In such a scope text
        renders as outside one, and text without `@` costs nothing more. When
        that parse finds numbered tables or figures, the document is parsed
        again in a scope holding their IDs. Only resolvable references split
        runs; every other one is reported.

        A chart's `id` is a target only when charts are drawn (principle V3:
        with charts off a chart block is a code block in every respect).
        Whether they are drawn is settled at render time, so when the two
        sets of targets differ the document is read both ways. The reading
        for this parser's own setting is returned with the other one pending
        (`pair_chart_readings`); the public entry points keep it in one
        record on the returned model (`fold_chart_reading`), and the renderer
        draws the given model or, when its setting is the other one and the
        model is still as parsed, the other reading. The second reading
        logs nothing, and a diagnostic only one reading has is logged by the
        renderer that uses that reading.

        Args:
            content: The decoded text.
            infer_metadata: Fill IB metadata from the body, as the file and
                stream parser (`parse_markdown_file`) does; the text parser
                (`parse`) keeps the profile's stand-in title (E8 pins both).
            frontmatter_present: The file opens with frontmatter; without it an
                IB profile may read the company from the title.
        """

        def read(targets: frozenset[str]) -> tuple[DocumentModel, list[str]]:
            # Ordered and without repeats; the dictionary keeps the order.
            found: dict[str, None] = {}

            def report(message: str) -> None:
                found.setdefault(message)

            scope = ReferenceScope(targets=targets, report=report) if targets else None
            with TextParser.reference_scope(scope or ReferenceScope(report=report)):
                model = self._parse_document(content, infer_metadata, frontmatter_present)
            return model, list(found)

        def finish(model: DocumentModel, found: list[str]) -> list[str]:
            # An ID that numbers nothing leaves its references without a target;
            # say why first (the renderer reports the same when nothing refers to it).
            # A chart's ID problem is the renderer's to report, when it draws
            # the chart: with charts off the block is a code panel.
            problems = [
                "Reference id " + problem
                for item, _, problem in numbered_items(model.elements)
                if problem is not None and not isinstance(item, NumberedChart)
            ]
            added = []
            reported = set(model.warnings)
            for message in [*problems, *found]:
                if message not in reported:
                    reported.add(message)
                    model.warnings.append(message)
                    added.append(message)
            return added

        first, first_found = read(frozenset())
        drawn = self.charts
        if drawn is None:
            drawn = first.metadata.extra.get("charts") is True
        targets = {flag: numbered_targets(first.elements, flag) for flag in (True, False)}
        model, found = read(targets[drawn]) if targets[drawn] else (first, first_found)
        messages = finish(model, found)
        if targets[True] == targets[False]:
            for message in messages:
                logger.warning("%s", message)
            return model
        if targets[not drawn]:
            token = self._SILENT_READING.set(True)
            try:
                other, other_found = read(targets[not drawn])
            finally:
                self._SILENT_READING.reset(token)
        else:
            other, other_found = first, first_found
        other_messages = finish(other, other_found)
        for message in messages:
            if message in other_messages:
                logger.warning("%s", message)
        own = [message for message in messages if message not in other_messages]
        other_own = [message for message in other_messages if message not in messages]
        pair_chart_readings(model, other, drawn, own, other_own)
        return model

    def _parse_document(
        self, content: str, infer_metadata: bool, frontmatter_present: bool
    ) -> DocumentModel:
        """Parse the document once under the active reference scope.

        With `infer_metadata` an IB profile fills metadata from the body here,
        inside the scope, so the title it infers is judged like any other
        (`_check_inferred_title`) and a value read from a body paragraph
        carries the references that resolve in it (`InferredText`).
        """
        lines = content.replace("\r\n", "\n").replace("\r", "\n").split("\n")

        # Parse frontmatter
        metadata, remaining_lines = FrontmatterParser.parse(lines, self.profile)
        # Required-text checks precede heading inference; length waits for terms.
        with document_validation():
            validate_term_sheet_metadata(metadata, check_length=False)
        self._financial_rules = get_profile(metadata.profile).is_ib
        self._term_sheet = metadata.profile == "term-sheet"
        self._parse_warnings = []
        self._title_runs = {}
        self._title_sources = {}
        # An empty mapping enables checking: every reference is then undefined.
        with document_validation():
            self._terms = (
                TermResolver(validate_terms(metadata.extra["terms"]), corpus=content)
                if "terms" in metadata.extra
                else None
            )
            validate_xml_strings(metadata)
            document_status(metadata)

        # Detect whether YAML frontmatter was present
        has_frontmatter = len(remaining_lines) < len(lines)
        remaining_lines = self._strip_comments(remaining_lines)
        remaining_lines = self._resolve_reference_links(remaining_lines)

        # Extract footnotes/references
        fenced_indices = FenceScanner.protected_indices(remaining_lines)
        # HTML cells are literal: no definition is taken out of them. Their
        # lines are still scanned for footnote marks, as before.
        table_indices = {
            index
            for start, end in self._html_table_blocks(remaining_lines)
            for index in range(start, end)
        }
        prose_lines = [
            line if index not in fenced_indices else ""
            for index, line in enumerate(remaining_lines)
        ]
        # Preserve line indices while masking code spans that cross source lines.
        scan_lines = TextParser._CODE_SPAN_RE.sub(
            lambda match: "CODE" + "\n" * match.group(0).count("\n"),
            "\n".join(prose_lines),
        ).split("\n")
        footnotes = FootnoteParser.extract_references(prose_lines) if self._financial_rules else {}
        input_warnings: list[str] = []
        invalid_character = self._INVALID_XML_CHAR_RE.search(content)
        if invalid_character is not None:
            input_warnings.append(
                f"XML-incompatible character U+{ord(invalid_character.group()):04X} in Markdown input"
            )
        explicit_references: set[int] = set()
        content_lines: list[str] = []
        for index, raw_line in enumerate(remaining_lines):
            if index in fenced_indices:
                content_lines.append(raw_line)
                continue
            match = self._EXT_FOOTNOTE_DEF_RE.match(raw_line.strip())
            if index in table_indices or not self._EXT_FOOTNOTE_DEF_RE.match(
                scan_lines[index].strip()
            ):
                match = None
            if match:
                number = _document_int(match.group(1))
                if number <= 0:
                    raise StrictValidationError("", ["Footnote IDs must be positive integers"])
                if number in footnotes:
                    input_warnings.append(f"Duplicate footnote definition: {number}")
                footnotes[number] = match.group(2)
            else:
                # A raw line is only scanned for footnote marks here.
                with TextParser.reference_scope(None):
                    runs = TextParser.parse_runs(scan_lines[index])
                explicit_references.update(
                    run.footnote_id for run in runs if run.footnote_id is not None
                )
                content_lines.append(raw_line)
        remaining_lines = content_lines
        for text in footnotes.values():
            TextParser.check_text(text, "footnote")

        # Parse elements
        elements = self._parse_elements(remaining_lines)
        input_warnings.extend(self._parse_warnings)

        # If no YAML frontmatter, extract metadata from document header
        if not has_frontmatter and self._financial_rules:
            elements = self._extract_header_metadata(metadata, elements)

        input_warnings.extend(
            f"Undefined footnote: {number}"
            for number in sorted(explicit_references - set(footnotes))
        )
        # Title inference follows what the author wrote, not a substituted value.
        written_title = metadata.title
        self._check_metadata_references(metadata)
        with TextParser.reference_scope(None):  # metadata never holds a field
            self._substitute_metadata(metadata)
        with document_validation():
            validate_term_sheet_metadata(metadata)
        model = DocumentModel(
            metadata=metadata,
            elements=elements,
            footnotes=footnotes,
            warnings=input_warnings,
            parsed_profile=metadata.profile,
            source_dir=self.base_dir,
            asset_roots=self.asset_roots,
            limits=self.limits,
        )
        if not self._financial_rules:
            first_heading = next(
                (
                    e.content
                    for e in elements
                    if e.element_type == ElementType.HEADING_1 and isinstance(e.content, Heading)
                ),
                None,
            )
            # Only the profile's stand-in or an empty title gives way to the first H1;
            # a written "Document" or "IB Report" stays the title.
            if (
                (isinstance(written_title, DefaultTitle) or written_title == "")
                and first_heading
                and first_heading.text
            ):
                metadata.title = first_heading.text
                if metadata.profile != "plain":  # where the heading becomes the title
                    self._check_inferred_title(first_heading, metadata.profile)
                if first_heading.runs:
                    metadata.display_runs["title"] = [
                        replace(run)
                        for run in self._title_runs.get(id(first_heading), first_heading.runs)
                    ]
                else:
                    self._keep_title_scripts(first_heading, metadata)
        with document_validation(errors=(ValueError, TypeError)):
            apply_table_specs(model)
        # Span markers are classified on raw cell source, before term text changes.
        for element in elements:
            if element.element_type == ElementType.TABLE and isinstance(element.content, Table):
                TableSpanResolver.resolve(element.content, metadata.profile)
        self._substitute_table_text(elements)
        model.warnings.extend(
            warning
            for element in elements
            if element.element_type == ElementType.TABLE and isinstance(element.content, Table)
            for warning in element.content.warnings
        )
        check_schedules(model)
        if "checks" in metadata.extra:
            with document_validation():
                checks = parse_checks(metadata.extra["checks"])
            values = dict(self._terms.values) if self._terms is not None else {}
            model.warnings.extend(evaluate_checks(checks, values))
        if self._terms is not None:
            model.warnings.extend(self._terms.warnings())
            unused = self._terms.unused()
            if unused:
                logger.info("Unused terms (defined but never referenced): %s", ", ".join(unused))
        if infer_metadata and self._financial_rules:
            title_heading = _infer_metadata_from_elements(
                model, allow_company_inference=not frontmatter_present
            )
            if title_heading is not None:
                self._check_inferred_title(title_heading, metadata.profile)
                if title_heading.runs:
                    self._keep_title_scripts(title_heading, metadata, title_heading.runs)
                else:
                    self._keep_title_scripts(title_heading, metadata)
        return model

    @staticmethod
    def _keep_title_scripts(
        heading: Heading,
        metadata: DocumentMetadata,
        runs: list[TextRun] | None = None,
        name: str = "title",
    ) -> None:
        """Keep the runs of a title read from a heading with an HTML script pair.

        A cover or opening shows its title as plain text and leaves the heading
        out of the body, so `# H<sub>2</sub>O` would never show its subscript.
        Such a title keeps the heading's runs in `metadata.display_runs`, which
        the cover and opening write raised or lowered; any other title keeps
        no runs and its plain text. The runs are read outside a reference
        scope: the title cannot hold a field and is judged elsewhere.

        Args:
            heading: The heading that became the title.
            metadata: The document's metadata.
            runs: The heading's parse-time runs, when it has them.
            name: `title`, or `subtitle` for an IB subtitle read from an H2.
        """
        if runs is None:
            if "<" not in heading.text:
                return
            with TextParser.reference_scope(None):
                runs = TextParser.parse_runs(heading.text)
        if any(isinstance(run, ScriptRun) for run in runs):
            metadata.display_runs[name] = [replace(run) for run in runs]

    def _check_inferred_title(self, heading: Heading, profile: str) -> None:
        """Report the references in a heading that became the document title.

        The title cannot hold a field. It is judged as written: a term value is
        never read as a reference, and neither is an escaped `@`.

        Args:
            heading: The first H1, as parsed.
            profile: The document's profile; a term sheet shows its title as
                inline Markdown, the others as plain text.
        """
        source, escaped_ats = self._title_sources.get(
            id(heading),
            (heading.text, heading.escaped_ats if isinstance(heading, MarkedHeading) else ()),
        )
        TextParser.check_text(
            source, "document title", markdown=profile == "term-sheet", escaped_ats=escaped_ats
        )

    # ── Term substitution ───────────────────────────────────────────────────

    def _term_runs(
        self,
        text: str,
        parse: Callable[[str], list[TextRun]],
        latex: bool = True,
    ) -> tuple[str, list[TextRun], bool]:
        """Parse one field's runs with this document's terms (see `_parse_term_runs`)."""
        return _parse_term_runs(text, parse, self._terms, latex=latex)

    def _substitute_heading(self, element: Element) -> Element:
        """Carry value runs for a heading that references terms.

        Resolve escapes once so escaped braces cannot become term references.

        Args:
            element: A parsed heading element.

        Returns:
            The same element; text and runs change only when a value is inserted.
        """
        heading = element.content
        if self._terms is None or not isinstance(heading, Heading):
            return element
        tokens: TokenMap = {}
        escaped_ats: tuple[int, ...] = ()
        escaped_tags: tuple[int, ...] = ()
        if element.element_type == ElementType.NUMBERED_HEADING:
            # Its text is already unescaped, so substitute from the source line.
            source = TextParser.tokenize_terms(element.raw_text, self._terms, tokens)
            tokenized = TextParser.cleanup_text(source)
            escaped_ats = TextParser.escaped_ats(source)
            escaped_tags = TextParser.escaped_script_tags(source)
        else:
            tokenized = TextParser.tokenize_terms(heading.text, self._terms, tokens)
        if tokens:
            if isinstance(heading, MarkedHeading):
                # Its offsets are those of the text without values; the runs
                # made here carry what they protected.
                heading = Heading(
                    level=heading.level, text=heading.text, is_numbered=heading.is_numbered
                )
                element.content = heading
            heading.text = restore_terms(tokenized, tokens)
            # HeadingRenderer drops bold markers because it bolds every run; the
            # references are judged on the text with them, as in body text. An
            # escaped script tag is escaped again, so it stays text.
            judged, judged_ats = TextParser.restore_escaped_tags(
                tokenized, escaped_tags, escaped_ats
            )
            text = judged.replace("**", "").strip()
            runs = TextParser.parse_judged_runs(text, judged, judged_ats)
            heading.runs = split_term_runs(runs, tokens)
            if any(isinstance(run, CrossReference) for run in runs):
                with TextParser.reference_scope(None):
                    plain = TextParser.parse_runs(text)
                self._title_runs[id(heading)] = split_term_runs(plain, tokens)
            self._title_sources[id(heading)] = (tokenized, escaped_ats)
        return element

    def _check_metadata_references(self, metadata: DocumentMetadata) -> None:
        """Report references in the title, subtitle and date, as written.

        These values cannot hold a field and may take term values, which are
        never read as references, so they are checked here before substitution.
        The title and subtitle are always checked; the date wherever a profile
        shows it (every profile but `plain`). A term sheet reads them as inline
        Markdown, the other profiles show them as plain text.

        Args:
            metadata: Frontmatter metadata before term substitution.
        """
        markdown = metadata.profile == "term-sheet"
        places: list[tuple[str, object]] = [
            ("document title", metadata.title),
            ("subtitle", metadata.subtitle),
        ]
        if metadata.profile != "plain":
            places.append(("frontmatter date", metadata.extra.get("date")))
        for place, value in places:
            if isinstance(value, str):
                TextParser.check_text(value, place, markdown=markdown)

    def _substitute_metadata(self, metadata: DocumentMetadata) -> None:
        """Substitute title, subtitle and date, keeping their runs for display."""
        if self._terms is None:
            return
        for name in ("title", "subtitle", "date"):
            source = metadata.extra.get(name) if name == "date" else getattr(metadata, name)
            if not isinstance(source, str):
                continue
            text, runs, substituted = self._term_runs(source, TextParser.parse_runs)
            if not substituted:
                continue
            metadata.display_runs[name] = runs
            if name == "date":
                metadata.extra[name] = text
            else:
                setattr(metadata, name, text)

    def _substitute_table_text(self, elements: list[Element]) -> None:
        """Substitute table captions, units, sources, dates and notes as untagged text.

        The renderer reads these fields as inline Markdown, so values are
        escaped to stay literal there.
        """
        if self._terms is None:
            return
        for element in elements:
            if element.element_type != ElementType.TABLE or not isinstance(element.content, Table):
                continue
            for name in ("caption", "unit", "source", "as_of", "note"):
                tokens: TokenMap = {}
                tokenized = TextParser.tokenize_terms(
                    getattr(element.content, name), self._terms, tokens
                )
                if tokens:
                    setattr(
                        element.content,
                        name,
                        restore_terms(tokenized, tokens, TextParser.escape_literal),
                    )

    @staticmethod
    def comment_spans(lines: list[str]) -> list[tuple[int, int]]:
        """Character spans of the HTML comments the parser omits.

        Offsets are in the lines joined by newlines. Fenced and inline code and
        an escaped `\\<!--` hold none; an unclosed comment runs to the end. A
        converted-document cleanup reads lines without these spans, so it reads
        the text the parser shows (`converted_md_cleaner`).

        Args:
            lines: Document lines.

        Returns:
            `(start, end)` pairs, end exclusive, in order.
        """
        text = "\n".join(lines)
        offsets: list[int] = []
        offset = 0
        for line in lines:
            offsets.append(offset)
            offset += len(line) + 1
        line_starts = {start: index for index, start in enumerate(offsets)}
        spans: list[tuple[int, int]] = []
        position = 0
        while position < len(text):
            if position in line_starts:
                block = FenceScanner.scan(lines, line_starts[position])
                if block:
                    position = offsets[block[2]] if block[2] < len(offsets) else len(text)
                    continue
            code = TextParser._CODE_SPAN_RE.match(text, position) if text[position] == "`" else None
            if code:
                position = code.end()
                continue
            if text.startswith("<!--", position) and (position == 0 or text[position - 1] != "\\"):
                close = text.find("-->", position + 4)
                end = close + 3 if close >= 0 else len(text)
                spans.append((position, end))
                position = end
                continue
            position += 1
        return spans

    @classmethod
    def comment_line_ranges(cls, lines: list[str]) -> list[tuple[int, int]]:
        """Line ranges that an HTML comment the parser omits touches.

        A converted-document cleanup keeps these lines in one block, as
        written, and reads there only the text the parser shows
        (`converted_md_cleaner`), so it agrees with the parser on what a
        comment hides. Ranges that share a line are joined.

        Args:
            lines: Document lines.

        Returns:
            `(first, end)` line indexes, end exclusive, in order.
        """
        text = "\n".join(lines)
        ranges: list[tuple[int, int]] = []
        for start, end in cls.comment_spans(lines):
            first = text.count("\n", 0, start)
            last = text.count("\n", 0, max(start, end - 1)) + 1
            if ranges and first < ranges[-1][1]:
                ranges[-1] = (ranges[-1][0], max(ranges[-1][1], last))
            else:
                ranges.append((first, last))
        return ranges

    @classmethod
    def _strip_comments(cls, lines: list[str]) -> list[str]:
        """Omit HTML comments while retaining fenced and inline code verbatim."""
        text = "\n".join(lines)
        pieces: list[str] = []
        last = 0
        for start, end in cls.comment_spans(lines):
            pieces.append(text[last:start])
            pieces.append("\n" * text[start:end].count("\n"))
            last = end
        pieces.append(text[last:])
        return "".join(pieces).split("\n")

    @staticmethod
    def _wrap_destination(destination: str) -> str:
        """Angle-bracket a definition's destination so any path form stays a link."""
        if any(character in destination for character in "<>\n"):
            return destination
        return "<" + destination + ">"

    @staticmethod
    def _html_table_blocks(lines: list[str]) -> list[tuple[int, int]]:
        """Line ranges of closed HTML tables outside code fences.

        HTML cell text is literal, so these lines reach the HTML reader as
        written: reference links are not expanded and footnote definitions are
        not taken out of them.

        Args:
            lines: Document lines.

        Returns:
            `(start, end)` pairs, end exclusive, in document order.
        """
        blocks: list[tuple[int, int]] = []
        index = 0
        while index < len(lines):
            fence = FenceScanner.scan(lines, index)
            if fence:
                index = fence[2]
                continue
            if HtmlTableParser.START_RE.match(lines[index]):
                end = HtmlTableParser.block_end(lines, index)
                if end is not None:
                    blocks.append((index, end))
                    index = end
                    continue
            index += 1
        return blocks

    @classmethod
    def _resolve_reference_links(cls, lines: list[str]) -> list[str]:
        """Collect link definitions and expand resolved references outside code."""
        literals: dict[str, str] = {}
        prefix = "\ue000REF"
        source = "\n".join(lines)
        while prefix in source:
            prefix += "X"

        def protect(value: str) -> str:
            token = prefix + str(len(literals)) + "\ue001"
            literals[token] = value
            return token

        pieces: list[str] = []
        tables = dict(cls._html_table_blocks(lines))
        index = 0
        while index < len(lines):
            block = FenceScanner.scan(lines, index)
            if block:
                pieces.append(protect("\n".join(lines[index : block[2]])))
                index = block[2]
            elif index in tables:
                pieces.append(protect("\n".join(lines[index : tables[index]])))
                index = tables[index]
            else:
                pieces.append(lines[index])
                index += 1
        source = TextParser._CODE_SPAN_RE.sub(
            lambda match: protect(match.group(0)), "\n".join(pieces)
        )
        source = TextParser._ESCAPE_RE.sub(lambda match: protect(match.group(0)), source)
        source = TextParser._INLINE_REFERENCE_RE.sub(lambda match: protect(match.group(0)), source)
        definitions: dict[str, str] = {}

        def label(value: str) -> str:
            return cls._REFERENCE_LABEL_SPACE_RE.sub(" ", value.strip()).casefold()

        def define(match: Match[str]) -> str:
            definitions.setdefault(label(match.group(1)), match.group(2) or match.group(3))
            return ""

        source = cls._LINK_DEFINITION_RE.sub(define, source)

        def resolve(match: Match[str]) -> str:
            destination = definitions.get(label(match.group(2) or match.group(1)))
            if destination is None:
                return match.group(0)
            return f"[{match.group(1)}]({cls._wrap_destination(destination)})"

        source = cls._REFERENCE_LINK_RE.sub(resolve, source)
        # Later protection layers may contain tokens from earlier layers, so a
        # token's text is restored through the same substitution, once per token.
        if literals:
            token_re = re.compile(re.escape(prefix) + "[0-9]+\ue001")
            restored: dict[str, str] = {}

            def restore(match: Match[str]) -> str:
                token = match.group(0)
                if token not in restored:
                    restored[token] = token_re.sub(restore, literals[token])
                return restored[token]

            source = token_re.sub(restore, source)
        return source.split("\n")

    # ── Element-level parsing ───────────────────────────────────────────────

    def _parse_elements(self, lines: list[str]) -> list[Element]:
        """Parse lines into elements"""
        elements: list[Element] = []
        i = 0
        in_references = False
        chart_number = 0
        last_start = -1
        # The line after the last numbered-list item read.
        numbered_end = -1

        while i < len(lines):
            # Every pass must consume at least one line. A branch that takes a
            # line it then cannot consume would repeat on it forever, so stop.
            if i <= last_start:
                raise RuntimeError(f"Markdown parser consumed no line at line {i + 1}")
            last_start = i
            raw_line = lines[i]
            line = self._strip_html_anchors(raw_line.strip()).strip()

            # ── References section gating ───────────────────────────────────
            if self._financial_rules and self._is_reference_header(line):
                in_references = True
                i += 1
                continue

            if in_references:
                if FootnoteParser.REFERENCE_PATTERN.match(line) or not line:
                    i += 1
                    continue
                in_references = False

            # ── Empty line ──────────────────────────────────────────────────
            if not line:
                i += 1
                continue

            # ── Separator ───────────────────────────────────────────────────
            if self.SEPARATOR_PATTERN.match(line):
                elements.append(
                    Element(
                        element_type=ElementType.SEPARATOR,
                        content=None,
                        raw_text=raw_line,
                    )
                )
                i += 1
                continue

            # ── Fenced code block ───────────────────────────────────────────
            code_block = FenceScanner.scan(lines, i)
            if code_block:
                fence_start = i
                language, code_lines, i = code_block
                code_text = "\n".join(code_lines).rstrip()

                if self._term_sheet and language == "confirmation":
                    source = "\n".join(lines[fence_start:i])
                    closed = i - fence_start == len(code_lines) + 2
                    if closed and not code_text.strip():
                        elements.append(
                            Element(ElementType.CONFIRMATION, ConfirmationBlock(source), source)
                        )
                    else:
                        reason = "non-empty" if closed else "unclosed"
                        self._parse_warnings.append(
                            f"Invalid confirmation fence ({reason}); original source kept as code"
                        )
                        elements.append(
                            Element(
                                ElementType.CODE_BLOCK,
                                CodeBlock(code=source, language=language),
                                source,
                            )
                        )
                    continue

                if language == "chart":
                    chart_number += 1
                    # With charts off the fence is a code block in every respect,
                    # so a closed one keeps its literal content, as below; the
                    # specification is read from the trimmed text.
                    chart_code = (
                        "\n".join(code_lines)
                        if i - fence_start == len(code_lines) + 2
                        else code_text
                    )
                    chart = Chart(code=chart_code, label=f"Chart {chart_number}")
                    try:
                        spec, ref_id = parse_chart(code_text)
                        if ref_id is not None:
                            chart = NumberedChart(code=chart_code, label=chart.label, ref_id=ref_id)
                        chart.spec = spec
                        if chart.spec.title:
                            chart.label += f" ({chart.spec.title})"
                    except ChartSpecError as exc:
                        chart.error = str(exc)
                    elements.append(Element(ElementType.CHART, chart, raw_line))
                    continue

                # ── diagram:flow → Diagram object ──────────────────────
                if language.startswith("diagram:"):
                    diagram = self._parse_diagram(language, code_text)
                    if diagram:
                        elements.append(
                            Element(
                                element_type=ElementType.DIAGRAM,
                                content=diagram,
                                raw_text=raw_line,
                            )
                        )
                        continue

                # ── ASCII art detection ────────────────────────────────
                is_ascii = CodeBlock.detect_ascii_art(code_text)
                # A closed fence is literal: its trailing blank lines and spaces stay.
                # An unclosed one runs to the end of the input, so its tail is trimmed.
                if i - fence_start == len(code_lines) + 2:
                    code_text = "\n".join(code_lines)

                elements.append(
                    Element(
                        element_type=ElementType.CODE_BLOCK,
                        content=CodeBlock(code=code_text, language=language, is_ascii_art=is_ascii),
                        raw_text=raw_line,
                    )
                )
                continue

            # ════════════════════════════════════════════════════════════════
            # NEW (v3): LaTeX block equations — checked early (high priority)
            # ════════════════════════════════════════════════════════════════

            # Case A: Single-line block: $$ E = mc^2 $$
            latex_expr = LaTeXParser.is_block_single_line(line)
            if latex_expr is not None:
                elements.append(
                    Element(
                        element_type=ElementType.LATEX_BLOCK,
                        content=LaTeXEquation(expression=latex_expr, is_block=True),
                        raw_text=line,
                    )
                )
                i += 1
                continue

            # Case B: Multi-line block: $$ (start delimiter)
            if LaTeXParser.is_block_start(line):
                latex_lines: list[str] = []
                i += 1
                while i < len(lines):
                    if LaTeXParser.is_block_start(lines[i]):
                        i += 1
                        break
                    latex_lines.append(lines[i])
                    i += 1

                expression = "\n".join(latex_lines).strip()
                if expression:
                    elements.append(
                        Element(
                            element_type=ElementType.LATEX_BLOCK,
                            content=LaTeXEquation(expression=expression, is_block=True),
                            raw_text=f"$$\n{expression}\n$$",
                        )
                    )
                else:
                    logger.warning("Empty LaTeX block equation at line %d — skipped", i)
                continue

            # ════════════════════════════════════════════════════════════════
            # NEW (v3): Base64 embedded images — checked before regular images
            # ════════════════════════════════════════════════════════════════

            if Base64ImageParser.is_base64_image(line):
                image, next_idx = Base64ImageParser.parse_multiline(lines, i)
                if image:
                    elements.append(
                        Element(
                            element_type=ElementType.IMAGE,
                            content=image,
                            raw_text=line[:100] + "..." if len(line) > 100 else line,
                        )
                    )
                    i = next_idx
                    continue
                # Fall through to regular parsing if Base64 parse failed

            # ── HTML table (converter output; spans become span markers) ────
            if HtmlTableParser.START_RE.match(line):
                end = HtmlTableParser.block_end(lines, i)
                if end is not None:
                    source = "\n".join(lines[i:end])
                    cells, header_rows, html_warnings = HtmlTableParser.parse(
                        source, self._terms, limits=self.limits
                    )
                    self._parse_warnings.extend(html_warnings)
                    if cells:
                        table = TableParser.from_cells(
                            cells,
                            [],
                            financial_rules=self._financial_rules,
                            terms=self._terms,
                            header_rows=header_rows,
                            limits=self.limits,
                        )
                        table.spans = True
                        elements.append(
                            Element(element_type=ElementType.TABLE, content=table, raw_text=source)
                        )
                    else:
                        self._parse_warnings.append(
                            f"HTML table at line {i + 1} has no cells; it was dropped"
                        )
                    i = end
                    continue
                self._parse_warnings.append(f"Unclosed HTML table at line {i + 1} was kept as text")

            # ── Table (collect all contiguous table lines) ──────────────────
            if self.TABLE_START_PATTERN.match(line):
                table_lines: list[str] = []
                while i < len(lines):
                    row = lines[i].strip()
                    if not row.startswith("|"):
                        # A row led by HTML anchors is read without them.
                        anchored = self._anchor_led_line(lines[i], self.TABLE_START_PATTERN)
                        if anchored is None or not anchored.startswith("|"):
                            break
                        row = anchored
                    table_lines.append(row)
                    i += 1
                table = TableParser.parse(
                    table_lines,
                    financial_rules=self._financial_rules,
                    terms=self._terms,
                    limits=self.limits,
                )
                elements.append(
                    Element(
                        element_type=ElementType.TABLE,
                        content=table,
                        raw_text="\n".join(table_lines),
                    )
                )
                continue

            # ── Headings (must be checked before numbered list) ─────────────
            if i + 1 < len(lines) and self._SETEXT_H1_RE.fullmatch(lines[i + 1].strip()):
                if not self._starts_new_block(line):
                    elements.append(
                        self._substitute_heading(
                            Element(
                                element_type=ElementType.HEADING_1,
                                content=Heading(level=1, text=line),
                                raw_text=raw_line + "\n" + lines[i + 1],
                            )
                        )
                    )
                    i += 2
                    continue
            element = self._try_parse_heading(line)
            if element:
                elements.append(self._substitute_heading(element))
                i += 1
                continue

            # ── Blockquote (merge consecutive > lines) ──────────────────────
            match = self.BLOCKQUOTE_PATTERN.match(line)
            if match:
                bq_lines: list[str] = []
                # The callout body is unescaped here and parsed again when
                # rendered, so where it held an escaped `@` is kept apart.
                sources: list[str] = []
                # What joins each line to the one before it: a space or a line break.
                joins: list[str] = []
                quote_tokens: TokenMap = {}
                after_blank = False
                while i < len(lines):
                    bq_match = self.BLOCKQUOTE_PATTERN.match(lines[i].strip())
                    if bq_match is None:
                        # A quote line led by HTML anchors is read without them.
                        anchored = self._anchor_led_line(lines[i], self.BLOCKQUOTE_PATTERN)
                        if anchored is not None:
                            bq_match = self._ANCHORED_QUOTE_RE.match(anchored)
                    if bq_match is None:
                        if lines[i].strip() != ">":
                            break
                        # A bare `>` in a quote breaks the line before the next
                        # quote line and shows nothing at the quote's end.
                        after_blank = True
                        i += 1
                        continue
                    source = bq_match.group(1)
                    if after_blank and self._QUOTE_LABEL_RE.match(TextParser.cleanup_text(source)):
                        # A line with its own label starts the next callout.
                        break
                    listed = self._list_match(self.BULLET_PATTERN, source) or self._list_match(
                        self.NUMBERED_LIST_PATTERN, source
                    )
                    joins.append("\n" if after_blank or listed else " ")
                    after_blank = False
                    if self._terms is not None:
                        # Callouts render their body without inline math.
                        source = TextParser.tokenize_terms(
                            source,
                            self._terms,
                            quote_tokens,
                            latex=False,
                        )
                    bq_lines.append(TextParser.cleanup_text(source))
                    sources.append(source)
                    i += 1

                title, body = self._extract_blockquote_title(bq_lines, joins)
                escaped_ats = self._quote_escaped_ats(sources, joins)
                source_body = self._quote_source_body(bq_lines, sources, joins)
                quote: Blockquote
                if quote_tokens:
                    # The runs made here carry what the offsets protected.
                    quote = Blockquote(text=restore_terms(body, quote_tokens), title=title)
                    runs = TextParser.parse_judged_runs(body, body, escaped_ats, plain=True)
                    if source_body is not None:
                        with TextParser.silent_reference_scope():
                            written = TextParser.parse_runs_plain(source_body)
                        if written != runs:
                            # The unescaped body reads an escape as syntax.
                            runs = written
                    quote.runs = split_term_runs(runs, quote_tokens)
                else:
                    if escaped_ats:
                        quote = MarkedBlockquote(text=body, title=title, escaped_ats=escaped_ats)
                    else:
                        quote = Blockquote(text=body, title=title)
                    if source_body is not None and self._quote_rereads_escapes(
                        body, escaped_ats, source_body
                    ):
                        # The renderer would parse the unescaped body again and
                        # read an escape as syntax; the runs read once from the
                        # source are rendered instead.
                        quote.runs = TextParser.parse_runs_plain(source_body)
                elements.append(
                    Element(
                        element_type=ElementType.BLOCKQUOTE,
                        content=quote,
                        raw_text=restore_terms("\n".join(bq_lines), quote_tokens),
                    )
                )
                continue

            # ── Bullet list ─────────────────────────────────────────────────
            match = self._list_match(self.BULLET_PATTERN, raw_line)
            if match:
                indent_level = self._get_indent_level(match.group(1))
                text, next_idx = self._collect_paragraph(lines, i, first_line=match.group(2))
                text, runs, _ = self._term_runs(text, TextParser.parse_runs)
                item = ListItem(
                    text=text,
                    runs=runs,
                    indent_level=indent_level,
                )
                elements.append(
                    Element(
                        element_type=ElementType.BULLET_LIST,
                        content=item,
                        raw_text="\n".join(lines[i:next_idx]),
                    )
                )
                i = next_idx
                continue

            # ── Numbered list ───────────────────────────────────────────────
            match = self._list_match(self.NUMBERED_LIST_PATTERN, raw_line)
            numbered_heading = (
                match is not None
                and self._is_numbered_heading(line)
                and not self._in_numbered_list(lines, i, match, elements, numbered_end)
            )
            if match and not numbered_heading:
                indent_level = self._get_indent_level(match.group(1))
                number = match.group(2)
                text, next_idx = self._collect_paragraph(lines, i, first_line=match.group(3))
                text, runs, _ = self._term_runs(text, TextParser.parse_runs)
                item = ListItem(
                    text=text,
                    runs=runs,
                    indent_level=indent_level,
                )
                elements.append(
                    Element(
                        element_type=ElementType.NUMBERED_LIST,
                        content=(number, item),
                        raw_text="\n".join(lines[i:next_idx]),
                    )
                )
                i = numbered_end = next_idx
                continue

            # ── Numbered heading fallback (e.g. "1. 서론") ─────────────────
            if numbered_heading:
                elements.append(
                    Element(
                        element_type=ElementType.NUMBERED_HEADING,
                        content=self._numbered_heading(line, 2),
                        raw_text=line,
                    )
                )
                i += 1
                continue

            # ── Regular image (non-Base64) ──────────────────────────────────
            match = self.IMAGE_PATTERN.match(line)
            file_image: Image | None = None
            if match:
                file_image = Image(alt_text=match.group(1), path=match.group(2) or match.group(3))
            elif self._HTML_IMAGE_LINE_RE.match(line):
                file_image = HtmlTableParser.image(line)
            else:
                # A `{#…}` that cannot number this image keeps the line as text;
                # the renderer reports it wherever such an image is written.
                file_image = self._parse_figure_line(line)
            if file_image is not None:
                if match or isinstance(file_image, Figure):
                    # The description is a caption line that cannot hold a field.
                    TextParser.check_text(file_image.alt_text, "image description")
                elements.append(
                    Element(element_type=ElementType.IMAGE, content=file_image, raw_text=line)
                )
                i += 1
                continue

            # ── Paragraph (with inline LaTeX detection) ─────────────────────
            paragraph_text, next_idx = self._collect_paragraph(lines, i)
            para_element = self._parse_paragraph(paragraph_text)
            # Header metadata needs source line boundaries before soft-wrap merging.
            para_element.raw_text = "\n".join(lines[i:next_idx])
            elements.append(para_element)
            i = next_idx

        return elements

    @classmethod
    def _list_match(cls, pattern: re.Pattern[str], raw_line: str) -> Match[str] | None:
        """Match a list line whose item holds text.

        A marker followed only by whitespace or HTML anchors (`1.   `, `-  `)
        starts no item: such a line is text, as `1. ` and `- ` are. The test is
        the one `_collect_paragraph` uses to end a paragraph, so an item it
        accepts always gives that method its first line to consume.

        Args:
            pattern: `BULLET_PATTERN` or `NUMBERED_LIST_PATTERN`.
            raw_line: The source line as written.

        Returns:
            The match, or None when the line is no list item.
        """
        match = pattern.match(raw_line)
        # The item text is the pattern's last group.
        if match is None or not cls._strip_html_anchors(match.group(pattern.groups)).strip():
            return None
        return match

    def _anchor_led_line(self, line: str, pattern: re.Pattern[str]) -> str | None:
        """Read a table or quote line that only its HTML anchors keep from matching.

        `_parse_elements` judges a line without any of its anchors, while a
        table or quote collects lines as written. A line led by anchors
        (`<a id="x"></a>| a |`) is judged a table or quote line but is not one
        as written; without this it is never consumed. It is read as the same
        line without the leading anchors and the whitespace around them, so
        the anchors are dropped as before a paragraph and everything after the
        marker stays as written.

        After a table or quote such a line continues the block, as it would
        without the anchors. No branch the main loop tries before tables and
        quotes can take it instead: a references header, separator, fence,
        math block or HTML table needs another first character, and a Base64
        image line must start with `![`. So on `c97841c` such a line was only
        ever reached by this block's branch, where it repeated forever.

        Args:
            line: The source line.
            pattern: `TABLE_START_PATTERN` or `BLOCKQUOTE_PATTERN`.

        Returns:
            The line without its leading anchors, or None when it is no line
            of the block even without its anchors.
        """
        source = line.strip()
        if not pattern.match(self._strip_html_anchors(source).strip()):
            return None
        return self._LEADING_ANCHORS_RE.sub("", source, count=1)

    def _collect_paragraph(
        self, lines: list[str], start_idx: int, first_line: str | None = None
    ) -> tuple[str, int]:
        """
        Collect contiguous paragraph lines and normalize Markdown line breaks.

        CommonMark semantics:
            - soft line break (single newline in paragraph) -> space
            - hard line break (trailing backslash or <br>; 2+ trailing spaces only
              with preserve_trailing_double_space_break=True) -> newline
        """
        working_lines: list[str] = []
        i = start_idx

        while i < len(lines):
            raw_line = first_line if i == start_idx and first_line is not None else lines[i]
            working = self._strip_html_anchors(raw_line)
            line = working.strip()

            if not line:
                break

            if i > start_idx and self._starts_new_block(line):
                break
            if (
                i > start_idx
                and i + 1 < len(lines)
                and self._SETEXT_H1_RE.fullmatch(lines[i + 1].strip())
            ):
                break

            working_lines.append(working)
            i += 1

        # A code span that crosses lines is literal: its `<br>`, trailing
        # backslash and spacing are not line breaks or spacing to normalise.
        # It is set aside whole before the line-level pass and its line endings
        # become single spaces, as a soft break between the lines would give.
        text = "\n".join(working_lines)
        spans: dict[str, str] = {}
        if "`" in text and "\n" in text:
            prefix = "\ue000LINES"
            while prefix in text:
                prefix += "X"

            def protect(match: Match[str]) -> str:
                if "\n" not in match.group(0):
                    return match.group(0)
                pieces = match.group(0).split("\n")
                last = len(pieces) - 1
                token = prefix + str(len(spans)) + "\ue001"
                # Lines are trimmed at the break as the paragraph trims them.
                spans[token] = " ".join(
                    piece.rstrip()
                    if index == 0
                    else piece.lstrip()
                    if index == last
                    else piece.strip()
                    for index, piece in enumerate(pieces)
                )
                return token

            text = TextParser._CODE_SPAN_RE.sub(protect, text)

        parts: list[str] = []
        use_hard_break = False
        for working in text.split("\n"):
            normalized, hard_break = self._normalize_working_line(working)
            if normalized:
                if parts:
                    parts.append("\n" if use_hard_break else " ")
                parts.append(normalized)
            use_hard_break = hard_break

        paragraph_text = "".join(parts).strip()
        for token, literal in spans.items():
            paragraph_text = paragraph_text.replace(token, literal)
        return paragraph_text, i

    def _starts_new_block(self, line: str) -> bool:
        """Return True when line should start a new non-paragraph block."""
        return bool(
            self.SEPARATOR_PATTERN.match(line)
            or FenceScanner.opening(line)
            or LaTeXParser.is_block_single_line(line) is not None
            or LaTeXParser.is_block_start(line)
            or Base64ImageParser.is_base64_image(line)
            or self.TABLE_START_PATTERN.match(line)
            or HtmlTableParser.START_RE.match(line)
            or self._HTML_IMAGE_LINE_RE.match(line)
            or self._try_parse_heading(line)
            or self.BLOCKQUOTE_PATTERN.match(line)
            or self.BULLET_PATTERN.match(line)
            or self.NUMBERED_LIST_PATTERN.match(line)
            or self.IMAGE_PATTERN.match(line)
            or self._parse_figure_line(line) is not None
            or self._is_reference_header(line)
        )

    @classmethod
    def _parse_figure_line(cls, line: str) -> Figure | None:
        """Read an image line ending in a Quarto-style ID, `![설명](파일){#fig-…}`.

        Only an ID that `figure_id_problem` accepts makes a figure. Any other
        `{#…}` ending keeps today's reading of the line as text; the renderer
        reports an image followed by `{#…}` wherever it stands, so the result
        does not depend on the lines around it.

        Args:
            line: One stripped source line.

        Returns:
            The figure, or None.
        """
        attribute = cls._FIGURE_ID_RE.search(line)
        if attribute is None:
            return None
        image = cls.IMAGE_PATTERN.match(line[: attribute.start()])
        if image is None:
            return None
        ref_id = attribute.group(1)
        path = image.group(2) or image.group(3)
        if figure_id_problem(ref_id, path, image.group(1)) is not None:
            return None
        return Figure(alt_text=image.group(1), path=path, ref_id=ref_id)

    def _normalize_paragraph_line(self, raw_line: str) -> tuple[str, bool]:
        """Normalize one paragraph source line and detect hard line breaks."""
        return self._normalize_working_line(self._strip_html_anchors(raw_line))

    def _normalize_working_line(self, working: str) -> tuple[str, bool]:
        """Normalize one paragraph line whose HTML anchors are already removed."""
        hard_break = False
        if self._HTML_BREAK_RE.search(working):
            hard_break = True
            working = self._HTML_BREAK_RE.sub("", working).rstrip()
        elif re.search(r"(?<!\\)\\\s*$", working):
            hard_break = True
            working = re.sub(r"\\\s*$", "", working).rstrip()
        elif self.preserve_trailing_double_space_break and re.search(r"[ \t]{2,}$", working):
            hard_break = True
            working = working.rstrip()

        return self._normalize_inline_spacing(working.strip()), hard_break

    @classmethod
    def _normalize_inline_spacing(cls, text: str) -> str:
        """Normalize excessive inline spacing for paragraph text."""
        if not text:
            return text

        text, literals = TextParser._protect_code_spans(text)
        normalized = cls._MULTISPACE_RE.sub(" ", text)
        normalized = cls._OPEN_PAREN_SPACE_RE.sub("(", normalized)
        normalized = cls._CLOSE_PAREN_SPACE_RE.sub(")", normalized)
        return TextParser._restore_code_spans([TextRun(text=normalized.strip())], literals)[0].text

    @classmethod
    def _strip_html_anchors(cls, text: str) -> str:
        """Remove HTML anchor tags that should not surface in rendered output."""
        if "<a" not in text.lower():
            return text
        return cls._HTML_ANCHOR_RE.sub("", text)

    def _get_indent_level(self, prefix: str) -> int:
        """Convert leading markdown indentation to a list nesting level."""
        expanded = prefix.replace("\t", "    ")
        level = max(0, len(expanded) // (2 if self._financial_rules else 4))
        self.limits.check(RejectionCode.LIMIT_LIST_DEPTH, level + 1)
        return level

    # ── Paragraph parsing (ENHANCED v3) ─────────────────────────────────────

    def _parse_paragraph(self, line: str) -> Element:
        """
        Parse a line as a paragraph, detecting inline LaTeX if present.

        If the line contains inline $...$ expressions, the resulting
        TextRuns will have is_latex=True for those segments, allowing
        the renderer to handle them appropriately.
        """
        has_latex = LaTeXParser.has_inline(line)
        text, runs, _ = self._term_runs(line, TextParser.parse_runs)

        para = Paragraph(
            text=text,
            runs=runs,
            has_inline_latex=has_latex,
        )

        return Element(
            element_type=ElementType.PARAGRAPH,
            content=para,
            raw_text=line,
        )

    # ── Heading parsing helpers ─────────────────────────────────────────────

    @staticmethod
    def _numbered_heading(line: str, level: int) -> Heading:
        """A numbered heading, whose text is unescaped here (see `MarkedHeading`)."""
        text = TextParser.cleanup_text(line)
        escaped_ats = TextParser.escaped_ats(line)
        escaped_tags = TextParser.escaped_script_tags(line)
        if escaped_tags:
            return TagMarkedHeading(
                level=level,
                text=text,
                is_numbered=True,
                escaped_ats=escaped_ats,
                escaped_tags=escaped_tags,
            )
        if escaped_ats:
            return MarkedHeading(level=level, text=text, is_numbered=True, escaped_ats=escaped_ats)
        return Heading(level=level, text=text, is_numbered=True)

    def _try_parse_heading(self, line: str) -> Element | None:
        """Try to parse line as a heading"""

        # Numbered heading (**1. Title**)
        if self._financial_rules and self.NUMBERED_HEADING_PATTERN.match(line):
            return Element(
                element_type=ElementType.NUMBERED_HEADING,
                content=self._numbered_heading(line, 1),
                raw_text=line,
            )

        # H5 and H6 share the deepest styled level (check longer prefixes first)
        match = self.DEEP_HEADING_PATTERN.match(line) or self.H4_PATTERN.match(line)
        if match:
            text = match.group(1).strip()
            return Element(
                element_type=ElementType.HEADING_4,
                content=Heading(level=4, text=text),
                raw_text=line,
            )

        # H3
        match = self.H3_PATTERN.match(line)
        if match:
            text = match.group(1).strip()
            return Element(
                element_type=ElementType.HEADING_3,
                content=Heading(level=3, text=text),
                raw_text=line,
            )

        # H2
        match = self.H2_PATTERN.match(line)
        if match:
            text = match.group(1).strip()
            return Element(
                element_type=ElementType.HEADING_2,
                content=Heading(level=2, text=text),
                raw_text=line,
            )

        # H1
        match = self.H1_PATTERN.match(line)
        if match:
            text = match.group(1).strip()
            return Element(
                element_type=ElementType.HEADING_1,
                content=Heading(level=1, text=text),
                raw_text=line,
            )

        return None

    def _is_numbered_heading(self, line: str) -> bool:
        """
        Determine if a numbered line (e.g. "1. 서론") is a section heading
        rather than a list item.

        Heuristics:
            - Short title (≤ ~40 chars after the number)
            - Starts with Korean or an English letter
            - Does NOT contain sentence-ending punctuation mid-line
            - Number ≤ 20 (unlikely section numbers above this)
        """
        if not self._financial_rules:
            return False
        match = self._NUMBERED_HEADING_HEURISTIC.match(line.strip())
        if not match:
            return False

        try:
            number = int(match.group(1))
        except ValueError:
            # Too long for Python to convert; no section number is that long.
            return False
        title_part = match.group(2).strip()

        # Reject unreasonably high section numbers
        if number > 20:
            return False

        if len(title_part) <= 40:
            # Reject if it ends with sentence-ending patterns
            if re.search(r"[다요음함임됨것수점]\.$", title_part):
                return False
            return True

        return False

    def _in_numbered_list(
        self,
        lines: list[str],
        index: int,
        match: Match[str],
        elements: list[Element],
        numbered_end: int,
    ) -> bool:
        """Whether a numbered line that looks like a heading stands in a list.

        The heading rule reads a line alone, so every short item of an
        ordinary list looked like a chapter. A line is a list item when it is
        indented, when the line right before it was read as a numbered item,
        when the line right after it is a numbered item, or when, blank lines
        aside, it follows a numbered list whose last top-level item has the
        number before its own (a loose list).

        Args:
            lines: The source lines.
            index: Index of the numbered line.
            match: Its `NUMBERED_LIST_PATTERN` match.
            elements: The elements read so far.
            numbered_end: Index of the line after the last numbered item read.

        Returns:
            True when the line is a list item, not a heading.
        """
        if match.group(1) or index == numbered_end:
            return True
        if index + 1 < len(lines) and self._list_match(
            self.NUMBERED_LIST_PATTERN, lines[index + 1]
        ):
            return True
        for element in reversed(elements):
            content = element.content
            if isinstance(content, tuple):
                number, item = content
            elif isinstance(content, ListItem):
                number, item = "", content
            else:
                break
            if item.indent_level == 0:
                # A heading's number has at most two digits.
                return 0 < len(number) <= 2 and int(number) + 1 == int(match.group(2))
        return False

    # ── Diagram parsing ─────────────────────────────────────────────────

    # Matches **key**: value  OR  **key:** value (colon inside or outside bold)
    _BOLD_KV_PATTERN = re.compile(r"^\*\*([^*:：]+)[:：]?\*\*\s*[:：]?\s*(.+)$")
    # Only fields actually consumed by CoverRenderer / office metadata rendering.
    _HEADER_METADATA_FIELDS = {
        "기준일": ("extra", "date"),
        "as of": ("extra", "date"),
        "작성일": ("extra", "date"),
        "report date": ("extra", "date"),
        "date": ("extra", "date"),
        "분석 대상 기간": ("extra", "analysis_period"),
        "analysis period": ("extra", "analysis_period"),
        "analysis_period": ("extra", "analysis_period"),
        "분석 기준": ("extra", "analysis_basis"),
        "analysis basis": ("extra", "analysis_basis"),
        "analysis_basis": ("extra", "analysis_basis"),
        "prepared by": ("analyst", ""),
        "작성자": ("analyst", ""),
        "analyst": ("analyst", ""),
        "institution": ("company", ""),
        "company": ("company", ""),
        "기관": ("company", ""),
        "sector": ("sector", ""),
        "업종": ("sector", ""),
        "ticker": ("ticker", ""),
        "prepared for": ("extra", "recipient"),
        "recipient": ("extra", "recipient"),
        "수신": ("extra", "recipient"),
        "subject_company": ("extra", "subject_company"),
        "report_type": ("extra", "report_type"),
    }

    def _parse_diagram(self, language: str, code_text: str) -> Diagram | None:
        """Parse a diagram:flow YAML block into a Diagram object."""
        try:
            data = load_yaml(code_text)
            if not isinstance(data, dict):
                return None

            diagram = Diagram(diagram_type=language.split(":", 1)[1] if ":" in language else "flow")
            diagram.title = data.get("title", "")
            diagram.notes = data.get("notes", [])

            for b in data.get("boxes", []):
                box = DiagramBox(
                    id=b["id"],
                    label=b.get("label", b["id"]),
                    pos=b.get("pos", [0, 0]),
                    style=b.get("style", "default"),
                )
                diagram.boxes.append(box)

            for a in data.get("arrows", []):
                arrow = DiagramArrow(
                    from_id=a["from"],
                    to_id=a["to"],
                    label=a.get("label", ""),
                    style=a.get("style", "solid"),
                )
                diagram.arrows.append(arrow)

            # The renderer cannot draw an arrow to a box that is not there; say so
            # (strict mode then rejects the document instead of dropping the arrow).
            known = {box.id for box in diagram.boxes}
            for arrow in diagram.arrows:
                if arrow.from_id not in known or arrow.to_id not in known:
                    self._parse_warnings.append(
                        f"Diagram arrow {arrow.from_id!r} -> {arrow.to_id!r} names a box "
                        "that is not defined; the arrow is not drawn"
                    )

            return diagram
        except Exception as e:
            logger.warning("Failed to parse diagram: %s", e)
            return None

    def _extract_header_metadata(
        self, metadata: DocumentMetadata, elements: list[Element]
    ) -> list[Element]:
        """Extract IB header metadata while retaining body content.

        Args:
            metadata: Metadata to populate when YAML frontmatter is absent.
            elements: Parsed elements retaining paragraph source line boundaries.

        Returns:
            Body elements, including the marked inferred subtitle and unknown labels.
        """
        filtered: list[Element] = []
        in_header = True
        title_found = False

        # Clear defaults that don't make sense without frontmatter
        metadata.company = ""

        for elem in elements:
            if in_header and elem.element_type in (
                ElementType.HEADING_1,
                ElementType.HEADING_2,
                ElementType.PARAGRAPH,
            ):
                # First H1 → title
                if (
                    not title_found
                    and elem.element_type == ElementType.HEADING_1
                    and isinstance(elem.content, Heading)
                ):
                    metadata.title = elem.content.text
                    self._keep_title_scripts(elem.content, metadata, elem.content.runs or None)
                    title_found = True
                    continue

                # Retain the inferred subtitle heading for cover-free rendering.
                if (
                    title_found
                    and not metadata.subtitle
                    and elem.element_type == ElementType.HEADING_2
                    and isinstance(elem.content, Heading)
                ):
                    metadata.subtitle = elem.content.text
                    self._keep_title_scripts(
                        elem.content, metadata, elem.content.runs or None, "subtitle"
                    )
                    elem.inferred_subtitle = True
                    filtered.append(elem)
                    continue

                if elem.element_type == ElementType.HEADING_2:
                    in_header = False

                # Each leading bold key-value source line is a separate field.
                if elem.element_type == ElementType.PARAGRAPH:
                    source_lines = elem.raw_text.split("\n")
                    line_index = 0
                    while line_index < len(source_lines):
                        normalized, _ = self._normalize_paragraph_line(source_lines[line_index])
                        kv_match = self._BOLD_KV_PATTERN.match(normalized)
                        if not kv_match:
                            break
                        key = kv_match.group(1).strip()
                        value = kv_match.group(2).strip()
                        mapped = self._HEADER_METADATA_FIELDS.get(key.lower())
                        if mapped:
                            field_name, extra_key = mapped
                            if field_name == "extra":
                                metadata.extra[extra_key] = value
                            else:
                                setattr(metadata, field_name, value)
                        else:
                            if line_index + 1 < len(source_lines):
                                following, _ = self._normalize_paragraph_line(
                                    source_lines[line_index + 1]
                                )
                                if not self._BOLD_KV_PATTERN.match(following):
                                    # Unknown labels remain ordinary prose, including soft wraps.
                                    break
                            filtered.append(self._parse_paragraph(normalized))
                        line_index += 1
                    if line_index == len(source_lines):
                        continue
                    if line_index:
                        # Ordinary prose ends the header and retains normal soft wrapping.
                        text, _ = self._collect_paragraph(source_lines, line_index)
                        elem = self._parse_paragraph(text)
                        elem.raw_text = "\n".join(source_lines[line_index:])
                    in_header = False
            else:
                if in_header:
                    in_header = False

            filtered.append(elem)

        return filtered

    def _is_reference_header(self, line: str) -> bool:
        """Check if line is a references section header"""
        stripped = line.strip().lower()
        cleaned = re.sub(r"^#{1,6}\s+", "", stripped)
        return cleaned.strip("* :：") in self._REFERENCE_KEYWORDS

    # ── Blockquote helpers ──────────────────────────────────────────────────

    @staticmethod
    def _join_quote_lines(lines: list[str], joins: list[str]) -> str:
        """Join a callout's lines, each after its own join.

        Args:
            lines: The callout's lines, perhaps without the first (a label alone).
            joins: For every line of the callout, what joins it to the line
                before: a space, or a line break after a bare `>` and before a
                list line. The first line shown has none.

        Returns:
            The callout body.
        """
        shown = joins[len(joins) - len(lines) :]
        return "".join(join + line for join, line in zip(shown, lines, strict=True)).strip()

    @staticmethod
    def _extract_blockquote_title(
        bq_lines: list[str],
        joins: list[str],
    ) -> tuple[str, str]:
        """
        Extract title from blockquote lines.
        If first line matches [시사점], [참고], etc., use it as title.

        Returns:
            (title, body_text)
        """
        title = "KEY INSIGHT"
        body_lines = bq_lines

        if bq_lines:
            first = bq_lines[0]
            label_match = MarkdownParser._QUOTE_LABEL_RE.match(first)
            if label_match:
                title = label_match.group(1).upper()
                remainder = label_match.group(2).strip()
                body_lines = ([remainder] if remainder else []) + bq_lines[1:]

        body = MarkdownParser._join_quote_lines(body_lines, joins)
        return title, body

    @classmethod
    def _quote_source_body(
        cls, bq_lines: list[str], sources: list[str], joins: list[str]
    ) -> str | None:
        """The callout body as written, before its escapes were resolved.

        It is the body `_extract_blockquote_title` gives, made from the source
        lines: the same label is taken off the first line (its brackets may be
        escaped) and the lines are joined the same way.

        Args:
            bq_lines: The unescaped quote lines.
            sources: The same lines as written (term references as tokens).
            joins: What joins each line to the one before (`_join_quote_lines`).

        Returns:
            The source body, or None when it cannot read differently from the
            unescaped body or the label cannot be found in the source line the
            same way.
        """
        # `cleanup_text` changes a line in exactly three ways: it resolves
        # escapes (only where a backslash stands), strips the line (the source
        # lines are stripped here too) and turns HTML breaks into newlines (only
        # where `<br>` stands). The parse of the source strips nothing else and
        # reads the same breaks, so a body with neither a backslash nor a break
        # reads the same both ways and needs no comparison.
        if not any(cls._QUOTE_REREAD_RE.search(source) for source in sources):
            return None
        lines = [source.strip() for source in sources]
        label = cls._QUOTE_LABEL_RE.match(bq_lines[0]) if bq_lines else None
        if label is not None:
            written = cls._QUOTE_SOURCE_LABEL_RE.match(lines[0])
            if written is None or written.group(1) != label.group(1):
                return None
            remainder = written.group(2).strip()
            lines = ([remainder] if remainder else []) + lines[1:]
        return cls._join_quote_lines(lines, joins)

    @staticmethod
    def _quote_rereads_escapes(body: str, escaped_ats: tuple[int, ...], source_body: str) -> bool:
        """Whether rendering the unescaped body differs from reading its source once.

        The renderer parses a callout body that has no runs (`CalloutRenderer`);
        that body was unescaped here, so an escaped `*`, `` ` ``, `<br>` and the
        like would be read as syntax. Both readings here are made silently, so
        the comparison adds no diagnostic. When they agree, the body keeps no
        runs and the renderer parses and reports as before. When they differ,
        the caller parses the source once more in the parser's own scope and
        stores those runs: their reference diagnostics go to the model's
        warnings, as for a callout with term values, and the renderer does not
        parse the body again.

        Args:
            body: The unescaped body.
            escaped_ats: Offsets of escaped `@` in `body`.
            source_body: The body as written.

        Returns:
            True when the two readings give different runs.
        """
        with TextParser.silent_reference_scope():
            rendered = (
                TextParser.parse_judged_runs(body, body, escaped_ats, plain=True)
                if escaped_ats
                else TextParser.parse_runs_plain(body)
            )
            written = TextParser.parse_runs_plain(source_body)
        return rendered != written

    @classmethod
    def _quote_escaped_ats(cls, sources: list[str], joins: list[str]) -> tuple[int, ...]:
        """Offsets in a callout body of each `@` its lines escape.

        As in `TextParser.escaped_ats`, the lines are unescaped and joined twice
        with an escaped `@` written as two different characters; the offsets
        where the two bodies differ are those `@`.

        Args:
            sources: The callout's lines as written (after `> `).
            joins: What joins each line to the one before (`_join_quote_lines`).

        Returns:
            The offsets in the body `_extract_blockquote_title` makes, in order.
        """
        if not any("\\@" in source for source in sources):
            return ()
        _, first = cls._extract_blockquote_title(
            [TextParser.cleanup_text(source, at_as="0") for source in sources], joins
        )
        _, second = cls._extract_blockquote_title(
            [TextParser.cleanup_text(source, at_as="1") for source in sources], joins
        )
        return tuple(
            index
            for index, (one, other) in enumerate(zip(first, second, strict=True))
            if one != other
        )


logger.addFilter(lambda record: not MarkdownParser._SILENT_READING.get())


# ═══════════════════════════════════════════════════════════════════════════════
# ENCODING UTILITIES (ENHANCED v3)
# ═══════════════════════════════════════════════════════════════════════════════


def _read_with_encoding(file_path: str, limits: InputLimits = DEFAULT_LIMITS) -> str:
    """Read a file without statistically misdetecting valid UTF-8 Korean text."""
    return _decode_bytes(read_input_file(Path(file_path), limits), label=file_path)


# ═══════════════════════════════════════════════════════════════════════════════
# CONVENIENCE FUNCTION
# ═══════════════════════════════════════════════════════════════════════════════


def _decode_bytes(raw_bytes: bytes, label: str = "<stream>", *, detect: bool = True) -> str:
    """Prefer deterministic UTF-8/Korean decoding, then optional detection.

    Args:
        raw_bytes: The bytes to decode.
        label: The input's name for the error message.
        detect: Ask the optional charset-normalizer when the three encodings
            fail. False keeps the result the same whether it is installed.

    Returns:
        The decoded text.
    """
    for encoding in ("utf-8-sig", "euc-kr", "cp949"):
        try:
            return raw_bytes.decode(encoding)
        except UnicodeDecodeError:
            continue
    if detect:
        try:
            from charset_normalizer import from_bytes

            result = from_bytes(raw_bytes).best()
            if result and result.encoding:
                logger.debug("Encoding detected by charset_normalizer: %s", result.encoding)
                return str(result)
        except ImportError:
            pass
        except Exception as exc:
            logger.debug("Encoding detector failed: %s", exc)
    raise UnicodeDecodeError(
        "multiple", raw_bytes, 0, min(1, len(raw_bytes)), f"Failed to decode {label}"
    )


def parse_markdown_file(
    source: "str | BinaryIO",
    profile: str | None = None,
    *,
    asset_roots: Sequence[str | Path] = (),
    limits: InputLimits = DEFAULT_LIMITS,
    charts: bool | None = None,
) -> DocumentModel:
    """
    Parse a markdown file or stream into a DocumentModel.

    Accepts a file path (str) or a binary stream (BinaryIO).
    Tries UTF-8 (with or without BOM), then EUC-KR and CP949; the optional
    charset-normalizer is asked only when all of those fail.

    Args:
        source: Path to the markdown file, or a readable binary stream.
        asset_roots: Operator-supplied folders added to the source-file folder.
        limits: Immutable caller policy; the original bytes are checked before decoding.
        charts: The caller's `charts` override, as given to the renderer (see
            `MarkdownParser`); None follows the frontmatter.

    Returns:
        A DocumentModel containing all parsed content

    Raises:
        FileNotFoundError: If source is a path and the file does not exist
        UnicodeDecodeError: If none of the attempted encodings work
    """
    from stream_utils import is_stream

    if is_stream(source):
        raw_bytes = read_input_stream(cast(BinaryIO, source), limits)
        content = _decode_bytes(raw_bytes, label="<stream>")
        label = "<stream>"
    else:
        content = _read_with_encoding(str(source), limits)
        label = str(source)

    lines = content.splitlines()
    _, remaining_lines = FrontmatterParser.parse(lines, profile=profile)
    frontmatter_present = remaining_lines is not lines

    base_dir = None if is_stream(source) else Path(str(source)).resolve().parent
    roots = (*((base_dir,) if base_dir is not None else ()), *asset_roots)
    parser = MarkdownParser(
        profile=profile, base_dir=base_dir, asset_roots=roots, limits=limits, charts=charts
    )
    # IB metadata is filled from the body inside the parse, where references are judged.
    parsed = parser._parse_content(
        content, infer_metadata=True, frontmatter_present=frontmatter_present
    )

    def localise(model: DocumentModel) -> None:
        """Resolve the theme, house, logo and image paths of a parsed file against its folder."""
        from stream_utils import is_stream

        if not is_stream(source) and model.metadata.extra.get("theme") not in {
            None,
            "default",
            "mono",
        }:
            theme_path = Path(model.metadata.extra["theme"])
            if not theme_path.is_absolute():
                model.metadata.extra["theme"] = str(Path(str(source)).resolve().parent / theme_path)

        house = model.metadata.extra.get("house")
        if not is_stream(source) and isinstance(house, str) and house.strip():
            house_path = Path(house)
            if not house_path.is_absolute():
                model.metadata.extra["house"] = str(
                    (Path(str(source)).resolve().parent / house_path).resolve()
                )

        style = model.metadata.extra.get("style")
        if base_dir is not None and isinstance(style, dict) and isinstance(style.get("logo"), str):
            logo = style["logo"].strip()
            if logo and not logo.lower().startswith("data:") and not Path(logo).is_absolute():
                # Anchor the written destination without following links yet: the
                # asset helper must resolve written and decoded candidates separately.
                with document_validation(errors=(ValueError, OSError)):
                    model.metadata.extra["style"] = {
                        **style,
                        "logo": str(Path(str(base_dir / logo)).absolute()),
                    }

        if not is_stream(source):
            source_dir = Path(str(source)).resolve().parent
            for element in model.elements:
                if isinstance(element.content, Image):
                    image = element.content
                    if (
                        image.path
                        and not image.base64_data
                        and not re.match(
                            r"^(?:[a-zA-Z][a-zA-Z0-9+.-]*://|data:)", image.path, re.IGNORECASE
                        )
                    ):
                        image_path = Path(image.path)
                        if not image_path.is_absolute():
                            image.path = str(source_dir / image_path)

    # A document with chart IDs was read two ways; each reading gets the
    # file's folders before the second is kept with the first.
    localise(parsed)
    other = pending_chart_reading(parsed)
    if other is not None:
        localise(other)
    fold_chart_reading(parsed)
    model = parsed
    logger.info(
        "Parsed %s: %d elements, %d footnotes, latex_blocks=%d, images=%d",
        label,
        len(model.elements),
        len(model.footnotes),
        sum(1 for e in model.elements if e.element_type == ElementType.LATEX_BLOCK),
        sum(1 for e in model.elements if e.element_type == ElementType.IMAGE),
    )

    return model
