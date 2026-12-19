"""Document profiles, validated metadata and request-local rendering options.

Changelog (feature port):
    - Immutable section presets and opt-in charts resolved in the shared path.
    - Typed presentation themes, including PR #5's uppercase field names.

Changelog (term-sheet foundation):
    - Register term-sheet metadata/style contracts and explicit table span options.
    - Accept a text-only table `note` in every profile.

Changelog (captions):
    - A table spec `id` (`tbl-…`) numbers the table's caption; the caption is required.

Changelog (IB table rules):
    - NEW: explicit `total_rows` / `subtotal_rows` body-row lists in every profile.
    - NEW: per-table `negative` style (paren, minus, triangle) for `type: financial` tables.

Changelog (charts, E10):
    - NEW: `chart_style` (standard | classic) option and frontmatter key; chart
      source, note and total words follow the profile family like TOC_TITLE.
"""

import math
import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, fields, replace
from decimal import Decimal
from pathlib import Path
from types import MappingProxyType
from typing import Any, cast

from docx.shared import Inches, Pt, RGBColor

from document_model import (
    DefaultTitle,
    DocumentMetadata,
    DocumentModel,
    ElementType,
    NumberedTable,
    ScriptRun,
    Table,
    TableCell,
    TableType,
    reference_id_problem,
)
from input_safety import InputLimits, document_validation, load_yaml, validate_xml_strings
from numeric_checks import (
    Quantity,
    ScheduleSpec,
    check_schedule,
    check_total_rows,
    money_unit,
    read_quantity,
)
from render_styles import IBStyle
from term_variables import term_cell_text


@dataclass(frozen=True)
class DocumentProfile:
    """Defaults for a document type; explicit options may override composition."""

    name: str
    is_ib: bool = False
    cover: bool = False
    toc: bool = False
    disclaimer: bool = False
    confidential: bool = False
    a4: bool = True


PROFILES = {
    "ib-report": DocumentProfile("ib-report", True, True, True, True, True, False),
    "ib-memo": DocumentProfile("ib-memo", is_ib=True, confidential=True),
    "plain": DocumentProfile("plain"),
    "office-letter": DocumentProfile("office-letter"),
    "business-report": DocumentProfile("business-report"),
    "meeting-minutes": DocumentProfile("meeting-minutes"),
    "term-sheet": DocumentProfile("term-sheet", confidential=True),
}


def get_profile(name: str) -> DocumentProfile:
    """Resolve a supported profile and reject spelling mistakes."""
    if name not in PROFILES:
        raise ValueError("Unknown profile {!r}; choose {}".format(name, ", ".join(PROFILES)))
    return PROFILES[name]


def default_metadata(profile: str = "ib-report") -> DocumentMetadata:
    """Return neutral metadata for office documents, legacy defaults for IB."""
    if get_profile(profile).is_ib:
        return DocumentMetadata(profile=profile)
    return DocumentMetadata(
        title=DefaultTitle("Document"), company="", sector="", analyst="", profile=profile
    )


def document_version(metadata: DocumentMetadata) -> str:
    """Return the frontmatter `version` as display text, or "" when absent or blank.

    The value keeps the existing metadata display coercion: an unquoted YAML
    number renders as YAML read it (`1.10` becomes `1.1`), so authors quote it.

    Args:
        metadata: Parsed or hand-built document metadata.

    Returns:
        Version text without surrounding spaces.
    """
    value = metadata.extra.get("version")
    return "" if value is None else str(value).strip()


DOCUMENT_STATUSES = ("draft", "final")


def document_status(metadata: DocumentMetadata) -> str:
    """Return the frontmatter `status` ("draft" or "final"), or "" when absent.

    Args:
        metadata: Parsed or hand-built document metadata.

    Returns:
        The status; "draft" marks every page with a removable DRAFT watermark.

    Raises:
        ValueError: The status is present but is not exactly draft or final, so
            a misspelling cannot silently drop the draft marking.
    """
    if "status" not in metadata.extra:
        return ""
    value = metadata.extra["status"]
    if not isinstance(value, str) or value not in DOCUMENT_STATUSES:
        raise ValueError(f"status must be draft or final, not {value!r}")
    return value


def validate_term_sheet_metadata(metadata: DocumentMetadata, check_length: bool = True) -> None:
    """Validate term-sheet display text before generic title inference.

    Args:
        metadata: Parsed or caller-built metadata; other profiles are unchanged.
        check_length: Apply Word's 255-character property limit. The parser skips
            it before `{{term}}` substitution, then validates the displayed text.

    Raises:
        ValueError: A required title is absent, not text, or exceeds Word's limit.
    """
    if metadata.profile != "term-sheet":
        return
    title = metadata.title
    if not isinstance(title, str) or title.strip() in {"", "Document", "IB Report"}:
        raise ValueError("term-sheet title must be an explicit non-empty string")
    if check_length and len(title) > 255:
        raise ValueError("term-sheet title must not exceed 255 characters")
    if not isinstance(metadata.subtitle, str):
        raise ValueError("term-sheet subtitle must be a string")
    if not check_length:
        # The default and the length limit both apply to the displayed text.
        return
    if len(metadata.subtitle) > 255:
        raise ValueError("term-sheet subtitle must not exceed 255 characters")
    if not metadata.subtitle.strip():
        metadata.subtitle = "Term Sheet"
        # A blank substituted subtitle falls back; its empty display runs are stale.
        metadata.display_runs.pop("subtitle", None)


@dataclass(frozen=True)
class RenderOptions:
    """Explicit caller overrides; None inherits frontmatter/profile defaults.

    Asset roots are additive caller settings and never inherit document values.
    Limits inherit the parsed model unless the caller explicitly overrides them.
    """

    include_cover: bool | None = None
    include_toc: bool | None = None
    include_disclaimer: bool | None = None
    separator_mode: str | None = None
    profile: str | None = None
    theme: str | None = None
    strict: bool | None = None
    confidential: bool | None = None
    charts: bool | None = None
    chart_style: str | None = None
    preset: str | None = None
    house: str | None = None
    term_tags: bool | None = None
    # Additive operator-only folders; never inherited from YAML or presets.
    asset_roots: tuple[str | Path, ...] = ()
    # None inherits the parsed model's policy, never frontmatter or house/theme data.
    limits: InputLimits | None = None


# `standard` is the IB/consulting chart style (E10, the default since
# 2026-11-14); `classic` draws the first three chart types as before it.
CHART_STYLES = ("standard", "classic")


PRESETS: Mapping[str, RenderOptions] = MappingProxyType(
    {
        "ib-report": RenderOptions(),
        "termsheet": RenderOptions(
            include_cover=False, include_toc=False, include_disclaimer=False
        ),
        "legal-memo": RenderOptions(
            include_cover=False, include_toc=True, include_disclaimer=False
        ),
        "lecture-note": RenderOptions(
            include_cover=True, include_toc=True, include_disclaimer=False
        ),
    }
)


def get_preset(name: str | None) -> RenderOptions:
    """Resolve an immutable section bundle, with None supplying no overrides.

    Args:
        name: Built-in preset name, independent of the document profile.

    Returns:
        An immutable bundle of optional section toggles.
    """
    if name is None:
        return RenderOptions()
    if not isinstance(name, str) or name not in PRESETS:
        raise ValueError("Unknown preset {!r}; choose {}".format(name, ", ".join(PRESETS)))
    return PRESETS[name]


@dataclass(frozen=True)
class ResolvedOptions:
    """Fully resolved, immutable settings for one conversion."""

    profile: DocumentProfile
    cover: bool
    toc: bool
    disclaimer: bool
    confidential: bool
    separator_mode: str
    theme: str | None
    strict: bool
    charts: bool
    house: str | None = None
    term_tags: bool = True
    chart_style: str = "standard"


def resolve_options(metadata: DocumentMetadata, options: RenderOptions) -> ResolvedOptions:
    """Resolve CLI/API > frontmatter > profile, validating known settings."""
    with document_validation(not options.profile):
        profile = get_profile(options.profile or metadata.profile)
    with document_validation():
        layout = metadata.extra.get("layout", {})
        if not isinstance(layout, dict):
            raise ValueError("layout must be a YAML mapping")
    allowed = {
        "cover",
        "toc",
        "disclaimer",
        "confidential",
        "separator_mode",
        "strict",
        "term_tags",
    }
    unknown = set(layout) - allowed
    with document_validation(errors=(ValueError, TypeError)):
        if unknown:
            raise ValueError("Unknown layout settings: {}".format(", ".join(sorted(unknown))))

    caller_preset = get_preset(options.preset)
    with document_validation():
        yaml_preset = get_preset(metadata.extra.get("preset"))

    def flag(key: str, override: bool | None, default: bool) -> bool:
        attribute = "include_" + key
        caller_value = getattr(caller_preset, attribute, None)
        yaml_value = getattr(yaml_preset, attribute, None)
        value = default if yaml_value is None else yaml_value
        value = layout.get(key, value)
        if caller_value is not None:
            value = caller_value
        if override is not None:
            value = override
        with document_validation(override is None):
            if not isinstance(value, bool):
                raise ValueError(f"layout.{key} must be true or false")
        return value

    separator = options.separator_mode or layout.get("separator_mode", "auto")
    with document_validation(not options.separator_mode, errors=(ValueError, TypeError)):
        if separator not in {"auto", "rule", "page-break"}:
            raise ValueError("separator_mode must be auto, rule or page-break")
    theme = options.theme if options.theme is not None else metadata.extra.get("theme")
    with document_validation(options.theme is None):
        if theme is not None and not isinstance(theme, str):
            raise ValueError("theme must be a name or YAML file path")
    charts = options.charts if options.charts is not None else metadata.extra.get("charts", False)
    with document_validation(options.charts is None):
        if not isinstance(charts, bool):
            raise ValueError("charts must be true or false")
    chart_style = (
        options.chart_style
        if options.chart_style is not None
        else metadata.extra.get("chart_style", "standard")
    )
    with document_validation(options.chart_style is None):
        if chart_style not in CHART_STYLES:
            raise ValueError("chart_style must be " + " or ".join(CHART_STYLES))
    house = options.house if options.house is not None else metadata.extra.get("house")
    with document_validation(options.house is None):
        if house is not None and (not isinstance(house, str) or not house.strip()):
            raise ValueError("house must be a YAML file path")
    term_tags = (
        options.term_tags if options.term_tags is not None else layout.get("term_tags", True)
    )
    with document_validation(options.term_tags is None):
        if not isinstance(term_tags, bool):
            raise ValueError("layout.term_tags must be true or false")
    return ResolvedOptions(
        profile=profile,
        cover=flag("cover", options.include_cover, profile.cover),
        toc=flag("toc", options.include_toc, profile.toc),
        disclaimer=flag("disclaimer", options.include_disclaimer, profile.disclaimer),
        confidential=flag("confidential", options.confidential, profile.confidential),
        separator_mode=separator,
        theme=theme,
        strict=flag("strict", options.strict, False),
        charts=charts,
        house=house,
        term_tags=term_tags,
        chart_style=chart_style,
    )


def load_style(profile: DocumentProfile, theme: str | None = None) -> IBStyle:
    """Build an isolated style from a profile and a validated presentation theme.

    Args:
        profile: Profile defaults, including its numbering policy.
        theme: default, mono, or a YAML path with typed presentation fields.

    Returns:
        A new immutable style; no global values are changed.
    """
    style = IBStyle()
    if profile.name == "ib-memo":
        style = replace(
            style,
            BODY_SPACE_AFTER=Pt(6),
            H2_SPACE_BEFORE=Pt(10),
            TOP_MARGIN=Inches(0.79),
            BOTTOM_MARGIN=Inches(0.79),
            LEFT_MARGIN=Inches(0.85),
            RIGHT_MARGIN=Inches(0.85),
        )
    if not profile.is_ib or theme == "mono":
        style = replace(
            style,
            NAVY=RGBColor(32, 32, 32),
            NAVY_HEX="202020",
            HEADING_FONT="Malgun Gothic",
            BODY_FONT="Malgun Gothic",
            H1_SIZE=Pt(16),
            BODY_SIZE=Pt(11),
            BODY_LINE_SPACING=1.2,
            TOP_MARGIN=Inches(0.79),
            BOTTOM_MARGIN=Inches(0.79),
            LEFT_MARGIN=Inches(0.79),
            RIGHT_MARGIN=Inches(0.79),
            TABLE_HEADER_BG="EEEEEE",
            TABLE_HEADER_COLOR=RGBColor(32, 32, 32),
            TABLE_ZEBRA=False,
            BODY_JUSTIFY=False,
            HEADING_BORDER=False,
            NATIVE_NUMBERING=True,
            TOC_TITLE="목차",
            PAGE_LABEL="",
            PAGE_OF_LABEL=" / ",
            CHART_NEGATIVE_COLOR=RGBColor(64, 64, 64),
            CHART_SOURCE_LABEL="자료",
            CHART_NOTE_LABEL="주",
            CHART_TOTAL_LABEL="합계",
        )
    if profile.name == "office-letter":
        style = replace(style, BODY_LINE_SPACING=1.45, BODY_SPACE_AFTER=Pt(8))
    if profile.name == "term-sheet":
        color = "202020" if theme == "mono" else "1A2270"
        style = replace(
            style,
            NAVY=RGBColor.from_string(color),
            NAVY_HEX=color,
            HEADING_FONT="Malgun Gothic",
            BODY_FONT="Malgun Gothic",
            BODY_SIZE=Pt(9),
            TABLE_HEADER_SIZE=Pt(9),
            TABLE_BODY_SIZE=Pt(9),
            SMALL_SIZE=Pt(8),
            H1_SIZE=Pt(14),
            H2_SIZE=Pt(13),
            H2_SPACE_BEFORE=Pt(15),
            H2_SPACE_AFTER=Pt(7),
            H3_SIZE=Pt(10),
            H3_SPACE_BEFORE=Pt(12),
            H3_SPACE_AFTER=Pt(5),
            BODY_LINE_SPACING=1.05,
            BODY_SPACE_AFTER=Pt(3),
            TOP_MARGIN=Inches(18 / 25.4),
            BOTTOM_MARGIN=Inches(16 / 25.4),
            LEFT_MARGIN=Inches(15 / 25.4),
            RIGHT_MARGIN=Inches(15 / 25.4),
            TABLE_HEADER_BG="DCE3F5",
            TABLE_ZEBRA=False,
            BODY_JUSTIFY=False,
            HEADING_BORDER=False,
        )
    if not theme or theme in {"default", "mono"}:
        return style
    path = Path(theme)
    data = load_yaml(path.read_text(encoding="utf-8-sig"))
    validate_xml_strings(data)
    return apply_theme(style, profile, data)


def apply_theme(style: IBStyle, profile: DocumentProfile, data: object) -> IBStyle:
    """Validate a theme using the same rules for files and self-contained report houses."""
    if not isinstance(data, dict):
        raise ValueError("Theme must be a YAML mapping")
    aliases = {
        "body_font",
        "heading_font",
        "korean_font",
        "body_size",
        "primary_color",
        "margin_mm",
    }
    attributes = {
        field.name
        for field in fields(IBStyle)
        if not field.name.startswith("STYLE_") and field.name != "NATIVE_NUMBERING"
    }
    if set(data) - (aliases | attributes):
        raise ValueError(
            "Unknown theme settings: {}".format(
                ", ".join(sorted(map(str, set(data) - (aliases | attributes))))
            )
        )
    values: dict[str, Any] = {}
    for key, attribute in [
        ("body_font", "BODY_FONT"),
        ("heading_font", "HEADING_FONT"),
        ("korean_font", "KOREAN_FONT"),
    ]:
        if key in data:
            if not isinstance(data[key], str) or not data[key].strip():
                raise ValueError(f"{key} must be a non-empty font name")
            values[attribute] = data[key]
    if "korean_font" in data:
        values.update(COVER_FONT=data["korean_font"], TOC_FONT=data["korean_font"])
    if "body_size" in data:
        size = data["body_size"]
        if isinstance(size, bool) or not isinstance(size, (int, float)) or not 6 <= size <= 30:
            raise ValueError("body_size must be between 6 and 30 points")
        values["BODY_SIZE"] = Pt(size)
    if "primary_color" in data:
        color = _ThemeSchema.color("primary_color", data["primary_color"])
        values.update(NAVY=RGBColor.from_string(color.upper()), NAVY_HEX=color.upper())
        if profile.is_ib:
            values["TABLE_HEADER_BG"] = color.upper()
    if "margin_mm" in data:
        margin = data["margin_mm"]
        if (
            isinstance(margin, bool)
            or not isinstance(margin, (int, float))
            or not 5 <= margin <= 60
        ):
            raise ValueError("margin_mm must be between 5 and 60")
        for key in ["TOP_MARGIN", "BOTTOM_MARGIN", "LEFT_MARGIN", "RIGHT_MARGIN"]:
            values[key] = Inches(margin / 25.4)
    explicit = {}
    for key in data:
        if key in attributes:
            explicit[key] = _ThemeSchema.convert(key, data[key], getattr(style, key))
    conflicts = set(values) & set(explicit)
    if any(values[key] != explicit[key] for key in conflicts):
        raise ValueError("Conflicting theme aliases: " + ", ".join(sorted(conflicts)))
    values.update(explicit)
    # Keep RGB/OOXML representations aligned unless both are explicitly supplied.
    for rgb, hex_key in (
        ("NAVY", "NAVY_HEX"),
        ("LIGHT_GRAY", "LIGHT_GRAY_HEX"),
        ("ACCENT_BLUE", "ACCENT_BLUE_HEX"),
    ):
        if rgb in values and hex_key not in values:
            values[hex_key] = str(values[rgb])
        elif hex_key in values and rgb not in values:
            values[rgb] = RGBColor.from_string(values[hex_key])
    if profile.is_ib and "NAVY" in values and "TABLE_HEADER_BG" not in values:
        values["TABLE_HEADER_BG"] = str(values["NAVY"])
    if "RED" in values and "CHART_NEGATIVE_COLOR" not in values:
        values["CHART_NEGATIVE_COLOR"] = values["RED"]
    return replace(style, **values)


class _ThemeSchema:
    """Strict scalar conversion for presentation fields, without shared mutation."""

    COLOR = re.compile(r"^#?([0-9a-fA-F]{6})$")

    @classmethod
    def color(cls, key: str, value: Any) -> str:
        if not isinstance(value, str) or not cls.COLOR.fullmatch(value):
            raise ValueError(f"{key} must be a six-digit hexadecimal color string")
        return value.lstrip("#").upper()

    @classmethod
    def convert(cls, key: str, value: Any, current: Any) -> Any:
        if isinstance(current, RGBColor):
            return RGBColor.from_string(cls.color(key, value))
        if key.endswith("_HEX") or key == "TABLE_HEADER_BG":
            return cls.color(key, value)
        if isinstance(current, bool):
            if not isinstance(value, bool):
                raise ValueError(f"{key} must be a boolean")
            return value
        if isinstance(current, (Pt, Inches, int, float)):
            if isinstance(value, bool) or not isinstance(value, (int, float)):
                raise ValueError(f"{key} must be numeric")
            try:
                finite = math.isfinite(value)
            except OverflowError:
                finite = False
            if not finite:
                raise ValueError(f"{key} must be finite")
            if isinstance(current, Pt):
                minimum = 0 if "SPACE" in key else 1
                if not minimum <= value <= 144:
                    raise ValueError(f"{key} must be between {minimum} and 144 points")
                return Pt(value)
            if isinstance(current, Inches):
                if not 0 <= value <= 3:
                    raise ValueError(f"{key} must be between 0 and 3 inches")
                return Inches(value)
            if isinstance(current, int):
                if not isinstance(value, int) or not 0 <= value <= 9:
                    raise ValueError(f"{key} must be an integer between 0 and 9")
                return value
            if not 0 < value <= 5:
                raise ValueError(f"{key} must be greater than 0 and at most 5")
            return float(value)
        if not isinstance(value, str) or (key.endswith("_FONT") and not value.strip()):
            raise ValueError(f"{key} must be a string (font names must be non-empty)")
        return value


def string_list(extra: dict[str, Any], key: str) -> list[str]:
    """Read a scalar or string list without stringifying mappings silently."""
    value = extra.get(key, [])
    if isinstance(value, str):
        return [value] if value.strip() else []
    if not isinstance(value, list) or not all(isinstance(v, str) and v.strip() for v in value):
        raise ValueError(f"{key} must be a string or a list of non-empty strings")
    return value


def validate_office_metadata(metadata: DocumentMetadata) -> None:
    """Validate structured fields used by office composers."""
    for key in ("recipients", "cc", "attachments", "attendees"):
        if key in metadata.extra:
            string_list(metadata.extra, key)
    sender = metadata.extra.get("sender", {})
    if not isinstance(sender, dict) or not all(isinstance(v, str) for v in sender.values()):
        raise ValueError("sender must be a mapping of text fields")
    if metadata.profile == "office-letter":
        if not string_list(metadata.extra, "recipients"):
            raise ValueError("office-letter requires recipients")
        if not sender.get("organization", "").strip():
            raise ValueError("office-letter requires sender.organization")
        letter = metadata.extra.get("letter", {})
        if not isinstance(letter, dict):
            raise ValueError("letter must be a YAML mapping")
        if set(letter) - {"appendix_heading", "appendix_label", "table_end"}:
            raise ValueError("Unknown letter settings")
        if any(not isinstance(v, str) or not v.strip() for v in letter.values()):
            raise ValueError("letter settings must be non-empty text")
        if "appendix_label" in letter and "appendix_heading" not in letter:
            raise ValueError("letter.appendix_label requires appendix_heading")
        if letter.get("table_end", "partial") != "partial":
            raise ValueError("letter.table_end must be 'partial'")


def header_labels(rows: Sequence[Sequence[str]]) -> list[str]:
    """Each column's header text across all header rows, following span markers.

    A `<<` cell takes the label of its owner to the left and a `^^` cell the one
    above, so every column under a merged header shares its label; distinct
    labels of one column are joined top to bottom with a space.

    Args:
        rows: Header rows as cell texts (span markers not yet resolved).

    Returns:
        One label per column of the widest row.
    """
    width = max((len(row) for row in rows), default=0)
    labels: list[str] = []
    for column in range(width):
        parts: list[str] = []
        for row_index in range(len(rows)):
            row, position = row_index, column
            text = ""
            while position < len(rows[row]):
                text = rows[row][position].strip()
                if text == "<<" and position > 0:
                    position -= 1
                elif text == "^^" and row > 0:
                    row -= 1
                else:
                    break
            if text and text not in ("<<", "^^") and text not in parts:
                parts.append(text)
        labels.append(" ".join(parts))
    return labels


# Table spec `negative`: (1,234), -1,234 or △1,234 in place of the written form and red.
NEGATIVE_STYLES = ("paren", "minus", "triangle")


def apply_table_specs(model: DocumentModel) -> None:
    """Apply explicit table semantics in document order, never infer a base case."""
    table_elements = [
        e
        for e in model.elements
        if e.element_type == ElementType.TABLE and isinstance(e.content, Table)
    ]
    tables = [cast(Table, e.content) for e in table_elements]
    table_ids: set[str] = set()
    specs = model.metadata.extra.get("tables", [])
    if not isinstance(specs, list) or len(specs) > len(tables):
        raise ValueError("tables must be a list with at most one specification per body table")
    if model.metadata.profile == "term-sheet":
        for table in tables:
            if table.spans is None:
                table.spans = True
    kinds = {
        "generic": TableType.GENERIC,
        "financial": TableType.FINANCIAL,
        "sensitivity": TableType.BEP_SENSITIVITY,
        "risk": TableType.RISK_MATRIX,
    }
    roles = {"text", "code", "date", "number", "money", "percent", "bps", "multiple"}
    for index, spec in enumerate(specs):
        if not isinstance(spec, dict):
            raise ValueError(f"tables[{index}] must be a mapping")
        unknown = set(spec) - {
            "type",
            "columns",
            "caption",
            "unit",
            "source",
            "as_of",
            "landscape",
            "base_case",
            "spans",
            "label_columns",
            "note",
            "header_rows",
            "schedule",
            "id",
            "total_rows",
            "total_tolerance",
            "subtotal_rows",
            "negative",
        }
        if unknown:
            raise ValueError("Unknown table settings: {}".format(", ".join(sorted(unknown))))
        table = tables[index]
        if "header_rows" in spec:
            count = spec["header_rows"]
            if type(count) is not int or not 1 <= count < len(table.rows):
                raise ValueError(
                    "Table header_rows must be an integer from 1 to the row count minus 1"
                )
            table.header_rows = count
            for row_index, row in enumerate(table.rows):
                row.is_header = row_index < count
                for cell in row.cells:
                    cell.is_header = row.is_header
        if "schedule" in spec:
            table.schedule = _schedule_spec(spec["schedule"], table.col_count)
        body_rows = len(table.rows) - table.header_rows
        for key in ("total_rows", "subtotal_rows"):
            if key in spec:
                setattr(table, key, _body_row_list(spec[key], key, body_rows))
        shared = sorted(set(table.total_rows) & set(table.subtotal_rows))
        if shared:
            raise ValueError(f"Table body row {shared[0]} is in both total_rows and subtotal_rows")
        if "total_tolerance" in spec:
            if not table.total_rows:
                raise ValueError("Table total_tolerance requires nonempty total_rows")
            _total_tolerance(spec)
        if "negative" in spec:
            # Display only: the amount is unchanged and red is dropped (owner decision D4).
            if not isinstance(spec["negative"], str) or spec["negative"] not in NEGATIVE_STYLES:
                raise ValueError("Table negative must be paren, minus or triangle")
            if spec.get("type") != "financial":
                raise ValueError("Table negative requires type: financial in the same spec")
            table.negative = spec["negative"]
        if "spans" in spec:
            if not isinstance(spec["spans"], bool):
                raise ValueError("Table spans must be true or false")
            table.spans = spec["spans"]
        if "label_columns" in spec:
            count = spec["label_columns"]
            if type(count) is not int or not 0 <= count < table.col_count:
                raise ValueError(
                    "Table label_columns must be an integer from 0 to column count minus 1"
                )
            table.label_columns = count
        if "type" in spec:
            if spec["type"] not in kinds:
                raise ValueError("Unknown table type: {}".format(spec["type"]))
            table.table_type = kinds[spec["type"]]
        columns = spec.get("columns", [])
        if not isinstance(columns, list) or (columns and len(columns) != table.col_count):
            raise ValueError("Table columns must match the table width")
        if any(not isinstance(c, str) or c not in roles for c in columns):
            raise ValueError("Unknown table column role")
        table.column_types = columns
        for key in ("caption", "unit", "source", "as_of", "note"):
            value = spec.get(key, "")
            if isinstance(value, (dict, list)):
                raise ValueError(f"Table {key} must be text")
            setattr(table, key, str(value))
        landscape = spec.get("landscape", False)
        if not isinstance(landscape, bool):
            raise ValueError("Table landscape must be true or false")
        table.landscape = landscape
        for row in table.rows:
            for cell in row.cells:
                cell.is_base_case = False
                cell.risk_level = None
        if table.table_type == TableType.RISK_MATRIX:
            column_labels = header_labels(
                [
                    [
                        cell.content if (shown := term_cell_text(cell)) is None else shown
                        for cell in header_row.cells
                    ]
                    for header_row in table.rows[: table.header_rows]
                ]
            )
            for body_row in table.rows[table.header_rows :]:
                for column_index, cell in enumerate(body_row.cells):
                    header = (
                        column_labels[column_index].lower()
                        if column_index < len(column_labels)
                        else ""
                    )
                    if any(
                        key in header
                        for key in ("impact", "probability", "영향", "확률", "등급", "level")
                    ):
                        value = "".join(run.text for run in cell.runs).lower()
                        for level, labels in [
                            ("high", ("high", "높음")),
                            ("medium", ("medium", "moderate", "중간", "보통")),
                            ("low", ("low", "낮음")),
                        ]:
                            if value in labels:
                                cell.risk_level = level
        if "base_case" in spec:
            base = spec["base_case"]
            if not isinstance(base, dict) or set(base) != {"row", "column"}:
                raise ValueError("base_case requires one-based row and column")
            row, column = base["row"], base["column"]
            body_rows = len(table.rows) - table.header_rows
            if (
                type(row) is not int
                or type(column) is not int
                or not (1 <= row <= body_rows and 1 <= column <= table.col_count)
            ):
                raise ValueError("base_case is outside the table body")
            if table.table_type != TableType.BEP_SENSITIVITY:
                raise ValueError("base_case requires a sensitivity table")
            table.rows[table.header_rows - 1 + row].cells[column - 1].is_base_case = True
        if "id" in spec:
            table_elements[index].content = _numbered_table(table, spec["id"], table_ids)


def _numbered_table(table: Table, ref_id: Any, seen: set[str]) -> NumberedTable:
    """Validate a table spec `id` and return the table carrying it.

    Args:
        table: The table after its other settings were applied.
        ref_id: The `id` value as written.
        seen: IDs of earlier tables in this document; extended with `ref_id`.

    Returns:
        A copy of the table with the reference ID.

    Raises:
        ValueError: The ID is not text, is malformed or repeated, or the table has no caption.
    """
    if not isinstance(ref_id, str):
        raise ValueError("Table id must be text")
    problem = reference_id_problem(ref_id, "tbl")
    if problem is not None:
        raise ValueError("Table id " + problem)
    if ref_id in seen:
        raise ValueError(f"Table id {ref_id!r} is used by more than one table")
    if not table.caption.strip():
        raise ValueError(f"Table id {ref_id!r} needs a caption: its number is written before it")
    seen.add(ref_id)
    values = {item.name: getattr(table, item.name) for item in fields(table)}
    return NumberedTable(**values, ref_id=ref_id)


def _body_row_list(raw: Any, key: str, body_rows: int) -> list[int]:
    """Validate an explicit list of one-based body rows (`total_rows`, `subtotal_rows`).

    Args:
        raw: The YAML value; integers only, never inferred from cell text.
        key: Specification key, for the message.
        body_rows: Number of rows after the header rows.

    Returns:
        The rows in the order written.

    Raises:
        ValueError: Not a list, a value that is not an integer from 1 to `body_rows`,
            or a row listed twice.
    """
    if not isinstance(raw, list) or any(
        type(row) is not int or not 1 <= row <= body_rows for row in raw
    ):
        raise ValueError(f"Table {key} must be a list of body row numbers from 1 to {body_rows}")
    seen: set[int] = set()
    for row in raw:
        if row in seen:
            raise ValueError(f"Table {key} lists body row {row} twice")
        seen.add(row)
    return list(raw)


_SCHEDULE_KEYS = {
    "repayment",
    "balance",
    "months",
    "principal",
    "total",
    "average_life",
    "tolerance",
}


def _schedule_spec(raw: Any, col_count: int) -> dict[str, Any]:
    """Validate a table's `schedule` spec; figures are resolved after term substitution.

    Args:
        raw: The spec mapping: one-based `repayment`, `balance` and optional
            `months` columns, optional `principal`, `total`, `average_life`
            and `tolerance`.
        col_count: Columns of the table.

    Returns:
        The spec with zero-based columns and the stated figures as written.

    Raises:
        ValueError: The spec is malformed.
    """
    required = {"repayment", "balance"}
    if not isinstance(raw, dict) or not required <= set(raw) or set(raw) - _SCHEDULE_KEYS:
        raise ValueError(
            "Table schedule needs one-based `repayment` and `balance` columns and may have "
            "`months`, `principal`, `total`, `average_life` and `tolerance`"
        )
    columns: dict[str, int | None] = {}
    for key in ("repayment", "balance", "months"):
        value = raw.get(key)
        if value is None and key == "months":
            columns[key] = None
            continue
        if type(value) is not int or not 1 <= value <= col_count:
            raise ValueError(f"Table schedule {key} must be a column number from 1 to {col_count}")
        columns[key] = value - 1
    chosen = [column for column in columns.values() if column is not None]
    if len(set(chosen)) != len(chosen):
        raise ValueError("Table schedule columns must differ")
    total = raw.get("total", False)
    if not isinstance(total, bool):
        raise ValueError("Table schedule total must be true (a last totals row) or false")
    for key in ("principal", "average_life", "tolerance"):
        value = raw.get(key)
        if value is not None and (
            isinstance(value, bool) or not isinstance(value, (int, float, str))
        ):
            raise ValueError(f"Table schedule {key} must be a number or text")
    if "average_life" in raw and columns["months"] is None:
        raise ValueError("Table schedule average_life needs the months column")
    stated = {key: raw.get(key) for key in ("principal", "average_life", "tolerance")}
    return {**columns, **stated, "total": total}


_TERM_ONLY_RE = re.compile(r"^\s*\{\{\s*([a-z][a-z0-9_]*)\s*\}\}\s*$")


def _stated(value: Any, terms: Mapping[str, Any]) -> Quantity:
    """Read a stated figure: a number, a `{{key}}` term reference or a displayed value."""
    if isinstance(value, (int, float)):
        return read_quantity(str(value))
    text = str(value)
    match = _TERM_ONLY_RE.match(text)
    if match:
        if match.group(1) not in terms:
            raise ValueError(f"undefined term {{{{{match.group(1)}}}}}")
        text = str(terms[match.group(1)])
    return read_quantity(text)


def _table_amount(quantity: Quantity, table: Table, what: str) -> tuple[Decimal, Decimal]:
    """An amount and its display step in table units; money is converted with the table `unit`."""
    if quantity.dimension == "plain":
        return quantity.value, quantity.step
    if quantity.dimension != "money":
        raise ValueError(f"the {what} is {quantity.dimension}, not an amount")
    unit = money_unit(table.unit)
    if unit is None:
        raise ValueError(f"a money {what} needs the table `unit` (for example 억원)")
    return quantity.value / unit, quantity.step / unit


def _resolved_schedule(table: Table, terms: Mapping[str, Any]) -> ScheduleSpec:
    """Build the schedule checker's spec, converting stated money to the table unit."""
    raw = table.schedule or {}
    principal = principal_step = None
    if raw.get("principal") is not None:
        principal, principal_step = _table_amount(
            _stated(raw["principal"], terms), table, "principal"
        )
    average_life = None
    if raw.get("average_life") is not None:
        stated_life = _stated(raw["average_life"], terms)
        if stated_life.dimension == "months":
            stated_life = Quantity(stated_life.value / 12, "years", stated_life.step / 12)
        elif stated_life.dimension not in ("years", "plain"):
            raise ValueError(f"average_life is {stated_life.dimension}, not years")
        average_life = stated_life
    tolerance = None
    if raw.get("tolerance") is not None:
        tolerance = abs(_table_amount(_stated(raw["tolerance"], terms), table, "tolerance")[0])
    return ScheduleSpec(
        repayment=raw["repayment"],
        balance=raw["balance"],
        months=raw.get("months"),
        principal=principal,
        principal_step=principal_step,
        total=raw["total"],
        average_life=average_life,
        tolerance=tolerance,
    )


def _schedule_cell_text(cell: TableCell) -> str:
    """A cell's text as the schedule check reads it.

    Text raised or lowered by an HTML `<sup>`/`<sub>` pair keeps its tags, so
    `10<sup>2</sup>` cannot be read as the amount 102 and is reported as
    unreadable, as it was before such pairs were drawn.

    A footnote mark (`200[^1]`, `[^1]200`) is no part of the amount and is
    left out: its run holds the note's number, which read `200[^1]` as 2001
    (2026-12-10). Text raised or lowered by `^…^` or `~…~` beside other text
    (`400^2^`) keeps a tag like an HTML pair, for the same reason: it shows
    400², or 400 with a legacy note mark, never 4002. A cell that is one
    raised or lowered run alone is read as before.

    Args:
        cell: A body cell after term substitution.

    Returns:
        The text passed to the arithmetic check.
    """
    shown = [run for run in cell.runs if run.footnote_id is None]
    beside = len([run for run in shown if run.text.strip()]) > 1
    pieces: list[str] = []
    for run in shown:
        raised = run.superscript or run.subscript
        if isinstance(run, ScriptRun) or (raised and beside and run.text.strip()):
            tag = "sup" if run.superscript else "sub"
            pieces.append(f"<{tag}>{run.text}</{tag}>")
        else:
            pieces.append(run.text)
    return "".join(pieces)


def check_schedules(model: DocumentModel) -> None:
    """Check every table with a `schedule` spec and add model warnings for disagreements.

    Runs after term substitution, so cells, the unit and stated figures are
    read as displayed. Strict rendering rejects the warnings.

    Args:
        model: Parsed model; `terms:` supplies `{{key}}` figures.
    """
    terms = model.metadata.extra.get("terms") or {}
    tables = [
        element.content
        for element in model.elements
        if element.element_type == ElementType.TABLE and isinstance(element.content, Table)
    ]
    for index, table in enumerate(tables, 1):
        if not table.schedule:
            continue
        try:
            spec = _resolved_schedule(table, terms if isinstance(terms, dict) else {})
        except ValueError as error:
            model.warnings.append(f"Table {index} schedule: {error}")
            continue
        rows = [
            [_schedule_cell_text(cell) for cell in row.cells]
            for row in table.rows[table.header_rows :]
        ]
        model.warnings.extend(
            f"Table {index} schedule: {problem}" for problem in check_schedule(rows, spec)
        )


_HEADING_TYPES = frozenset(
    {
        ElementType.HEADING_1,
        ElementType.HEADING_2,
        ElementType.HEADING_3,
        ElementType.HEADING_4,
        ElementType.NUMBERED_HEADING,
    }
)


def _total_tolerance(spec: Mapping[str, Any]) -> str | Decimal | None:
    """Read the optional policy without changing the table model or YAML values."""
    if "total_tolerance" not in spec:
        return None
    raw = spec["total_tolerance"]
    if isinstance(raw, str) and raw in ("exact", "rounded", "truncated", "legacy"):
        return raw
    if type(raw) in (int, float):
        value = Decimal(str(raw))
        if value.is_finite() and value >= 0:
            return value
    raise ValueError(
        "Table total_tolerance must be exact, rounded, truncated, legacy or a finite nonnegative number"
    )


def table_totals(model: DocumentModel) -> tuple[list[dict[str, Any]], int]:
    """Check every totals row a table spec lists and say where each finding is.

    The parsed model's cells are read as displayed, after term substitution
    (`numeric_checks.check_total_rows` gives the rules). The result is for
    the runner's `table_totals` list only (owner decision HD2, 2026-12-09):
    nothing is added to the model's warnings and no document is rejected.

    Args:
        model: Parsed model.

    Returns:
        The findings and the number of total cells compared. Each finding
        adds to the check's own keys the table's number (as its spec counts
        tables), its caption, its unit and the heading before it (or None), the totals
        row's first cell (`label`) and the column's header text (`header`,
        None for a finding about the whole row).
    """
    findings: list[dict[str, Any]] = []
    checked = 0
    heading: str | None = None
    index = 0
    specs = model.metadata.extra.get("tables", [])
    for element in model.elements:
        if element.element_type in _HEADING_TYPES:
            heading = getattr(element.content, "text", None) or heading
        if element.element_type != ElementType.TABLE or not isinstance(element.content, Table):
            continue
        index += 1
        table = element.content
        if not table.total_rows:
            continue
        body = table.rows[table.header_rows :]
        rows = [[_total_cell_text(cell) for cell in row.cells] for row in body]
        spec = specs[index - 1] if index <= len(specs) else {}
        found, count = check_total_rows(
            rows,
            table.total_rows,
            table.subtotal_rows,
            table.column_types,
            total_tolerance=_total_tolerance(spec),
        )
        checked += count
        for finding in found:
            column = finding["column"]
            label = rows[finding["row"] - 1][:1]
            findings.append(
                {
                    "table": index,
                    "caption": table.caption or None,
                    "unit": table.unit or None,
                    "heading": heading,
                    "label": label[0] if label else None,
                    "header": _column_header(table, column - 1) if column else None,
                    **finding,
                }
            )
    return findings, checked


def _total_cell_text(cell: TableCell) -> str | None:
    """A cell's text as the totals check reads it; None for a merged cell.

    A cell of a model built without the parser may hold its text in `content`
    alone.
    """
    if cell.merge:
        return None
    return _schedule_cell_text(cell) if cell.runs else cell.content


def _column_header(table: Table, column: int) -> str | None:
    """The text of a column's lowest header cell that is not merged into another."""
    for row in reversed(table.rows[: table.header_rows]):
        if column < len(row.cells) and not row.cells[column].merge:
            return row.cells[column].content or None
    return None
