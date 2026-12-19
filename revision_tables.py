"""Compare visible Word grids without manufacturing copies of merged cells."""

from collections.abc import Iterator
from dataclasses import dataclass
from typing import TypedDict

from docx.oxml.ns import qn
from lxml import etree

from content_checks import _differences, _plain_text, _visible_paragraphs
from input_safety import DEFAULT_LIMITS, RejectionCode


@dataclass(frozen=True, slots=True)
class Cell:
    text: str
    width: int = 1
    vertical: str = ""


type Grid = tuple[tuple[Cell, ...], ...]


class TableChange(TypedDict, total=False):
    kind: str
    table: int
    row: int
    column: int
    previous_row: int
    previous_column: int
    before: str
    after: str
    old_span: list[int | str]
    new_span: list[int | str]


def _property(node: etree._Element, path: str, fallback: str) -> str:
    prop = node.find("/".join(qn("w:" + part) for part in path.split("/")))
    return fallback if prop is None else str(prop.get(qn("w:val"), "continue"))


def grid(table: etree._Element) -> Grid:
    """Use physical tr/tc nodes for horizontal spans and vertical continuations."""
    words: dict[etree._Element, list[str]] = {}
    for p, text, _ in _visible_paragraphs(table, None, read_panels=True):
        cell = next(p.iterancestors(qn("w:tc")), None)
        if cell is not None and _plain_text(text):
            words.setdefault(cell, []).append(_plain_text(text))
    result: list[tuple[Cell, ...]] = []
    count = 0
    for row in table.findall(qn("w:tr")):
        cells: list[Cell] = []
        for node in row.findall(qn("w:tc")):
            width = int(_property(node, "tcPr/gridSpan", "1"))
            if width < 1:
                raise GridError("잘못된 표 병합 범위입니다.")
            count += width
            DEFAULT_LIMITS.check(RejectionCode.LIMIT_TABLE_CELLS, count)
            cells.append(
                Cell("\n".join(words.get(node, [])), width, _property(node, "tcPr/vMerge", ""))
            )
            cells.extend([Cell("", 0)] * (width - 1))
        result.append(tuple(cells))
    DEFAULT_LIMITS.check(
        RejectionCode.LIMIT_TABLE_CELLS, len(result) * max(map(len, result), default=0)
    )
    return tuple(result)


class GridError(ValueError):
    """A nonstandard table could not be compared safely."""


def _align(old: list[str], new: list[str]) -> list[tuple[int | None, int | None]]:
    """Align on surviving labels. Replacements are positional, never fuzzy matches."""
    pairs: list[tuple[int | None, int | None]] = []
    a = b = 0
    for i, j, k, end in _differences(old, new):
        pairs.extend(zip(range(a, i), range(b, k), strict=True))
        pairs.extend(
            (i + n if i + n < j else None, k + n if k + n < end else None)
            for n in range(max(j - i, end - k))
        )
        a, b = j, end
    pairs.extend(zip(range(a, len(old)), range(b, len(new)), strict=True))
    return pairs


def _columns(rows: Grid) -> list[str]:
    width = max(map(len, rows), default=0)
    first = rows[0] if rows else ()
    return [first[n].text if n < len(first) else "" for n in range(width)]


def _coordinates(
    columns: list[tuple[int | None, int | None]], left: int, right: int
) -> Iterator[tuple[int | None, int | None]]:
    """A removed row never scans the new table's width, or vice versa."""
    if not left:
        for b in range(right):
            yield None, b
    elif not right:
        for a in range(left):
            yield a, None
    else:
        yield from columns


def _compare(old: Grid, new: Grid, index: int) -> list[TableChange]:
    out: list[TableChange] = []
    columns = _align(_columns(old), _columns(new))
    for left, right in columns:
        if left is None and right is not None:
            out.append({"kind": "column_added", "table": index, "column": right + 1})
        if right is None and left is not None:
            out.append({"kind": "column_removed", "table": index, "previous_column": left + 1})
    labels = [row[0].text if row else "" for row in old]
    current = [row[0].text if row else "" for row in new]
    for i, j in _align(labels, current):
        if i is None and j is not None:
            out.append({"kind": "row_added", "table": index, "row": j + 1})
        if j is None and i is not None:
            out.append({"kind": "row_removed", "table": index, "previous_row": i + 1})
        previous = old[i] if i is not None else ()
        latest = new[j] if j is not None else ()
        for a, b in _coordinates(columns, len(previous), len(latest)):
            before = previous[a] if a is not None and a < len(previous) else None
            after = latest[b] if b is not None and b < len(latest) else None
            if before == after:
                continue
            entry = TableChange(table=index, kind="cell")
            if before is not None and a is not None and i is not None:
                entry["previous_row"], entry["previous_column"] = i + 1, a + 1
                entry["before"] = before.text
            if after is not None and b is not None and j is not None:
                entry["row"], entry["column"], entry["after"] = j + 1, b + 1, after.text
            if (
                before
                and after
                and (before.width, before.vertical) != (after.width, after.vertical)
            ):
                entry["old_span"] = [before.width, before.vertical]
                entry["new_span"] = [after.width, after.vertical]
            out.append(entry)
    return out


def table_changes(old: list[Grid], new: list[Grid]) -> list[TableChange]:
    """Tables are numbered in Word body order, including layout tables."""
    changes: list[TableChange] = []
    for n in range(max(len(old), len(new))):
        if n >= len(old):
            changes.append({"table": n + 1, "kind": "table_added"})
        elif n >= len(new):
            changes.append({"table": n + 1, "kind": "table_removed"})
        elif old[n] != new[n]:
            changes.extend(_compare(old[n], new[n], n + 1))
    return changes
