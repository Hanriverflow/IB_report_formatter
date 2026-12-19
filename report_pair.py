"""Opt-in side-by-side chart and short, editable table in the normal Word body."""

from docx.document import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from docx.shared import Emu, Pt
from docx.table import Table
from lxml import etree

from document_model import DocumentModel, ElementType


class PairError(ValueError):
    """The specified blocks cannot be laid out together without loss."""


def pair_index(model: DocumentModel, enabled: bool) -> int | None:
    key = model.metadata.extra.get("paired_table")
    if key is None:
        return None
    if not enabled or type(key) is not int or key < 1:
        raise PairError("paired_table requires an IB profile, charts enabled and a table number")
    indices = [n for n, e in enumerate(model.elements) if e.element_type == ElementType.TABLE]
    if key <= len(indices):
        index = indices[key - 1]
        if index + 1 < len(model.elements):
            if model.elements[index + 1].element_type == ElementType.CHART:
                return index
    raise PairError("paired_table must name a table immediately followed by a chart")


def _following(doc: Document, previous: etree._Element | None) -> list[etree._Element]:
    nodes = list(doc.element.body)
    start = 0 if previous is None else nodes.index(previous) + 1
    return [node for node in nodes[start:] if node.tag != qn("w:sectPr")]


def last_block(doc: Document) -> etree._Element | None:
    body = doc.element.body
    return body[-2] if len(body) >= 2 else None


def pair_chart(
    doc: Document, before_table: etree._Element | None, before_chart: etree._Element | None
) -> None:
    """Extend the existing grid, preserving original cell coordinates, runs and bookmarks."""
    nodes = _following(doc, before_table)
    tables = [item for item in nodes if item.tag == qn("w:tbl")]
    paragraphs = _following(doc, before_chart)
    if (
        len(tables) != 1
        or not paragraphs
        or any(item.tag != qn("w:p") for item in paragraphs)
        or sum(len(list(p.iter(qn("wp:inline")))) for p in paragraphs) != 1
    ):
        raise PairError("paired_table requires a rendered table and one inline chart")
    table = Table(tables[0], doc)
    columns = len(table.columns)
    if (
        not 2 <= columns <= 3
        or not 2 <= len(table.rows) <= 7
        or table._tbl.xpath(".//w:gridSpan | .//w:vMerge")
    ):
        raise PairError("paired_table supports 2–3 columns, 2–7 rows and no spans")
    section = doc.sections[-1]
    page, left, margin = section.page_width, section.left_margin, section.right_margin
    if page is None or left is None or margin is None or page <= left + margin:
        raise PairError("paired_table requires a known page width")
    width = page - left - margin
    share = int(width * 0.48)
    ratios = (0.57, 0.43) if columns == 2 else (0.48, 0.31, 0.21)
    for col, fraction in enumerate(ratios):
        size = Emu(round((width - share) * fraction))
        table.columns[col].width = size
        for cell in table.columns[col].cells:
            cell.width = size
    column = table.add_column(Emu(share))
    right = column.cells[0].merge(column.cells[-1])
    right.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    shape = doc.inline_shapes[-1]
    height = int(shape.height * (share * 0.93) / shape.width)
    shape.width = Emu(int(share * 0.93))
    shape.height = Emu(height)
    minimum = Emu((height + Pt(47)) // len(table.rows))
    for row in table.rows:
        row.height = minimum
    empty = right.paragraphs[0]._p
    for paragraph in paragraphs:
        right._tc.append(paragraph)
    right._tc.remove(empty)
