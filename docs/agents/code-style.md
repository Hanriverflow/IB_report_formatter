# Code style

Read for examples and for how to report an error, read a file or save a document.

## Type hints

Use built-in generics and `X | None`; import abstract types from `collections.abc`. `ruff check` enforces this (pyupgrade rules).
```python
from collections.abc import Mapping

def parse(lines: list[str]) -> tuple[DocumentMetadata, list[str]]:
    ...

def find(options: Mapping[str, str], key: str) -> str | None:
    ...

def render(self, model: DocumentModel) -> Document:
    ...
```

## Docstrings

Use Google-style docstrings with Args/Returns sections:
```python
def parse_cell(text: str, is_header: bool) -> TableCell:
    """
    Parse a single table cell.

    Args:
        text: Raw cell content from markdown
        is_header: Whether this cell is in the header row

    Returns:
        TableCell with content, runs, and detected properties
    """
```

## Data models

Use `@dataclass` with type hints. Use `frozen=True` for immutable config:
```python
@dataclass(frozen=True)
class IBStyle:
    """IB Bank styling constants"""
    NAVY: RGBColor = RGBColor(0, 51, 102)
    BODY_FONT: str = "Calibri"

@dataclass
class TableCell:
    """A cell in a table"""
    content: str
    runs: list[TextRun] = field(default_factory=list)
    is_numeric: bool = False
```

## Enums

Use `Enum` with `auto()` for type-safe element classification:
```python
class ElementType(Enum):
    HEADING_1 = auto()
    HEADING_2 = auto()
    PARAGRAPH = auto()
    TABLE = auto()
    LATEX_BLOCK = auto()
```

## Class organization

- Use `@staticmethod` for utility methods without self dependency
- Use `@classmethod` for factory methods or methods using class-level data
- Group related functionality into focused classes (single responsibility)

## Section comments

Use Unicode box-drawing for major sections:
```python
# ═══════════════════════════════════════════════════════════════════════════════
# SECTION NAME
# ═══════════════════════════════════════════════════════════════════════════════
```

## Changelog in docstrings

Document version changes in module docstrings:
```python
"""
MD Parser Module for IB Style Word Report Converter

Changelog (v3):
    - NEW: LaTeX block equation parsing ($$ ... $$)
    - ENHANCED: Encoding detection with charset_normalizer fallback
    - FIXED: heading level mapping (## -> level=2)
"""
```

## Element-level resilience

Non-strict rendering continues with diagnostics if an element fails. Strict rendering must reject the output before saving. The reference is the element loop in `IBDocumentRenderer` (`ib_renderer.py`):
```python
for idx, element in enumerate(model.elements):
    try:
        self._render_element(element)
    except InputLimitError:
        raise  # a limit is never turned into a placeholder
    except Exception as exc:
        message = f"Element {idx} ({element.element_type.name}): {exc}"
        self.errors.append(message)  # strict mode rejects the document on these
        logger.warning("%s", message)
        # Insert visible error marker in document
        p = self.doc.add_paragraph(style=STYLE.STYLE_IB_BODY)
        FontStyler.apply_run_style(
            p.add_run(f"[Render Error: {element.element_type.name}]"),
            italic=True,
            color=STYLE.RED,
        )
```

## Reading files

Handle Korean text encoding gracefully: read a file through `md_parser._read_with_encoding`, which applies the input-size limit, tries UTF-8, EUC-KR and CP949 in that order and then the optional charset-normalizer.

## Safe save with lock handling

```python
from md_to_word import safe_save

# Atomic save; when the file is open in Word it saves beside it under a
# timestamped name and returns that path.
saved_path = safe_save(doc, output_path)
```

## Naming

| Category       | Convention          | Example                        |
|----------------|---------------------|--------------------------------|
| Classes        | PascalCase          | `TableParser`, `IBDocumentRenderer` |
| Functions      | snake_case          | `parse_markdown_file`, `render_runs` |
| Constants      | UPPER_SNAKE_CASE    | `PARENT_DIR`, `OUTPUT_SUFFIX`  |
| Private        | Leading underscore  | `_BOLD_SPLIT_RE`, `_parse_cell` |
| Type aliases   | PascalCase          | `ElementContent`               |

## Logging

Use the `logging` module, not print statements:
```python
logger = logging.getLogger(__name__)

logger.info("Parsing: %s", self.md_file_path.name)
logger.warning("Table row %d has %d columns (expected %d)", i, len(cells), col_count)
logger.debug("Encoding detected: %s", result.encoding)
```

Custom formatter for CLI output:
```python
class LogFormatter(logging.Formatter):
    PREFIXES = {
        logging.INFO: "[INFO]",
        logging.WARNING: "[WARNING]",
        logging.ERROR: "[ERROR]",
    }

## Packages

The project uses `uv` for package management with `pyproject.toml`.
Install the optional features (better encoding) with `uv sync --extra full`.

- **pyyaml** - YAML frontmatter parsing
- **python-docx** - Word document generation
- **matplotlib** - Existing math and diagram rendering
- **charset-normalizer** (optional) - Better encoding detection for Korean text

Claude settings are in `.claude/settings.local.json` for allowed permissions.
