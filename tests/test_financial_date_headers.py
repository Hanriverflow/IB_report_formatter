"""A financial table's exact date or year header keeps its column's written dates.

Found on a converted investment memorandum: `2024.06` under `년도` printed as
`2,024.06`. Only the renderer reads the header; the parsed model is unchanged.
"""

from io import BytesIO

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from document_model import ElementType, TableType
from document_profiles import RenderOptions
from ib_render_tables import TableRenderer
from ib_renderer import IBDocumentRenderer
from md_parser import MarkdownParser


def _render(markdown: str, profile: str, **options):
    model = MarkdownParser(profile=profile).parse(markdown)
    renderer = IBDocumentRenderer(options=RenderOptions(profile=profile, **options))
    document = renderer.render(model)
    payload = BytesIO()
    document.save(payload)
    payload.seek(0)
    return model, Document(payload)


def _first_table(model):
    return next(
        element.content for element in model.elements if element.element_type == ElementType.TABLE
    )


def test_a_date_header_keeps_the_period_while_amounts_stay_formatted() -> None:
    markdown = """---
tables:
  - type: financial
---
| 항목 | 년도 | 금액 |
|---|---|---|
| 기간 | 2024.06 | 2024.06 |
"""
    model, document = _render(markdown, "ib-memo")
    table = _first_table(model)
    assert table.table_type == TableType.FINANCIAL
    assert table.column_types == []  # the model is not changed
    cells = document.tables[0].rows[1].cells
    assert cells[1].text == "2024.06"
    assert cells[2].text == "2,024.06"
    # A date column is a text column, as with an explicit `date` role.
    assert cells[1].paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert cells[2].paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.RIGHT


def test_every_listed_label_is_read_without_case_or_spacing() -> None:
    labels = ["년도", "연도", "기준월", "기준일", "연월", "일자", "날짜", "Date", "YEAR", "As  of"]
    header = "| " + " | ".join(labels) + " |"
    rule = "|" + "---|" * len(labels)
    body = "| " + " | ".join(["2024.06"] * len(labels)) + " |"
    markdown = f"---\ntables:\n  - type: financial\n---\n{header}\n{rule}\n{body}\n"
    _, document = _render(markdown, "ib-memo")
    assert [cell.text for cell in document.tables[0].rows[1].cells] == ["2024.06"] * len(labels)


def test_a_label_that_only_contains_a_date_word_does_not_decide() -> None:
    markdown = """---
tables:
  - type: financial
---
| 항목 | 년도별 매출 | 기준일자 |
|---|---|---|
| 매출 | 2024.06 | 2024.06 |
"""
    _, document = _render(markdown, "ib-memo")
    cells = document.tables[0].rows[1].cells
    assert [cells[1].text, cells[2].text] == ["2,024.06", "2,024.06"]


def test_spec_roles_win_over_the_header() -> None:
    markdown = """---
tables:
  - type: financial
    columns: [text, money]
---
| 항목 | 년도 |
|---|---|
| 매출 | 2024.06 |
"""
    model, document = _render(markdown, "ib-memo")
    assert _first_table(model).column_types == ["text", "money"]
    assert document.tables[0].cell(1, 1).text == "2,024.06"


def test_a_general_profile_table_is_not_read() -> None:
    markdown = """| 항목 | 년도 |
|---|---|
| 기간 | 2024.06 |
"""
    model, document = _render(markdown, "plain")
    assert _first_table(model).table_type == TableType.GENERIC
    assert document.tables[0].cell(1, 1).text == "2024.06"


def test_a_group_label_over_amount_columns_does_not_make_them_dates() -> None:
    markdown = """---
tables:
  - type: financial
---
<table>
<thead>
<tr><th rowspan="2">항목</th><th colspan="2">년도</th><th rowspan="2">기준월</th></tr>
<tr><th>금액</th><th>비율</th></tr>
</thead>
<tbody>
<tr><td>값</td><td>2024.06</td><td>2024.06</td><td>2024.06</td></tr>
</tbody>
</table>
"""
    model, document = _render(markdown, "ib-memo")
    table = _first_table(model)
    assert table.header_rows == 2
    cells = document.tables[0].rows[2].cells
    assert [cells[1].text, cells[2].text] == ["2,024.06", "2,024.06"]
    # A header merged down two rows still heads its own column.
    assert cells[3].text == "2024.06"


def test_a_term_sheet_financial_table_reads_the_header_too() -> None:
    markdown = """---
title: 가상 대출 주요조건
subtitle: Term Sheet
date: "2026-10-08"
prepared_by: 가상기관
disclaimer: 본 자료는 시험용 가상 예시입니다.
tables:
  - type: financial
    label_columns: 0
---

## 1. 상환일정

| 회차 | 기준월 | 원금 |
|---|---|---|
| 1 | 2024.06 | 1200 |
"""
    _, document = _render(markdown, "term-sheet", strict=True)
    table = next(table for table in document.tables if len(table.rows) == 2)
    cells = table.rows[1].cells
    assert [cells[1].text, cells[2].text] == ["2024.06", "1,200"]


def test_column_roles_are_read_once_per_table(monkeypatch: pytest.MonkeyPatch) -> None:
    """Role inference does not grow with body rows (`header_rows: 2`, many rows)."""
    calls: list[int] = []
    original = TableRenderer._read_column_roles

    def counting(self, table):
        calls.append(id(table))
        return original(self, table)

    monkeypatch.setattr(TableRenderer, "_read_column_roles", counting)
    rows = "".join(f"| Row {index} | {index * 100} |\n" for index in range(40))
    source = (
        "---\ntables:\n  - type: financial\n    header_rows: 2\n---\n\n"
        "| Label | Amount |\n|---|---|\n|  |  |\n" + rows
    )
    _render(source, "ib-memo", include_cover=False, include_toc=False, include_disclaimer=False)
    assert len(calls) == len(set(calls)) == 1


def _grid_widths(document) -> list[int]:
    grid = document.tables[0]._tbl.tblGrid
    return [int(column.get(qn("w:w"))) for column in grid.iterchildren(qn("w:gridCol"))]


def test_an_explicit_date_role_is_measured_on_its_written_text() -> None:
    """`20241231000000` is shown as written, so it is not measured as `20,241,231,000,000`.

    Text and code roles keep the earlier formatted measure (existing widths).
    """
    template = """---
tables:
  - type: financial
    columns: [text, {role}, money]
---
| Label | Period | Principal |
|---|---|---|
| First | 20241231000000 | 1000 |
"""
    _, as_date = _render(template.format(role="date"), "ib-memo")
    _, as_text = _render(template.format(role="text"), "ib-memo")
    for document in (as_date, as_text):
        shown = [cell.text for cell in document.tables[0].rows[1].cells]
        assert shown == ["First", "20241231000000", "1,000"]
    assert _grid_widths(as_date)[1] < _grid_widths(as_text)[1]
