"""Totals rows compared with the rows above them (hangeul-gosu review HD2).

The runner lists, under `table_totals`, each row a table spec names in
`total_rows` whose amounts differ from the sum of the rows above it, cannot
be added or cannot be a sum, and counts the compared total cells in
`table_totals_checked`. Only listed rows are checked, nothing is read from a
label such as `합계`, and neither key changes `ok` or the document (owner
decision HD2, 2026-12-09). Each seeded error is asserted on its own.
"""

import json
import time
from pathlib import Path

import pytest
from hypothesis import given, settings
from hypothesis import strategies as st

import document_profiles
from document_model import DocumentModel, Element, ElementType, Table, TableCell, TableRow
from document_profiles import table_totals
from md_parser import parse_markdown_file
from numeric_checks import check_total_rows
from scripts import agent_render
from scripts.agent_render import render_document
from scripts.sample_corpus import PROJECT_ROOT, sample_cases

# The table of the review (§3): 3,500 + 4,000 + 2,500 = 10,000, and the totals
# row, which has a blank cell, says 10,500.
SEEDED = """---
profile: business-report
title: 예산 집행 현황
tables:
  - caption: 항목별 예산
    unit: 천원
    total_rows: [4]
---
# 예산

| 항목 | 내용 | 금액 | 비율 |
|---|---|---|---|
| 도서 구입 | 학급 문고 | 3,500 | 35% |
| 강사 수당 | 외부 강사 | 4,000 | 40% |
| 운영비 | 소모품 | 2,500 | 25% |
| 합계 | | 10,500 | 100% |
"""

SEEDED_FINDING = {
    "table": 1,
    "caption": "항목별 예산",
    "unit": "천원",
    "heading": "예산",
    "label": "합계",
    "header": "금액",
    "kind": "mismatch",
    "row": 4,
    "column": 3,
    "stated": "10,500",
    "sum": "10,000",
    "difference": "500",
    "tolerance": "3",
    "rows": [1, 2, 3],
    "subtotals": False,
}


def render(tmp_path: Path, text: str) -> dict:
    source = tmp_path / "draft.md"
    source.write_text(text, encoding="utf-8")
    return render_document(str(source), str(tmp_path / "render-01"))


def document(rows: str, spec: str = "total_rows: [3]", header: str = "| 구분 | 금액 |") -> str:
    """A one-table document; `spec` is the table's specification, one key per line."""
    settings_ = "\n".join(f"    {line}" for line in spec.splitlines())
    columns = header.count("|") - 1
    return (
        "---\nprofile: business-report\ntitle: 시험\ntables:\n  -\n"
        f"{settings_}\n---\n\n{header}\n|{'---|' * columns}\n{rows}\n"
    )


def totals(tmp_path: Path, text: str) -> tuple[list[dict], int]:
    """The findings and the compared cells of a document read by the real parser."""
    source = tmp_path / "draft.md"
    source.write_text(text, encoding="utf-8")
    return table_totals(parse_markdown_file(str(source)))


def brief(findings: list[dict]) -> list[tuple]:
    """Each finding's kind, row, column and what it says."""
    said = {"mismatch": "sum", "not_a_sum": "reason", "unreadable": "text"}
    return [
        (item["kind"], item["row"], item["column"], item[said[item["kind"]]]) for item in findings
    ]


# ═══════════════════════════════════════════════════════════════════════════════
# THE RUNNER'S RESULT
# ═══════════════════════════════════════════════════════════════════════════════


def test_the_seeded_total_is_listed_and_the_document_stays_ok(tmp_path: Path) -> None:
    result = render(tmp_path, SEEDED)
    assert result["table_totals"] == [SEEDED_FINDING]
    # The ratio column (100%) is not added, so one total cell was compared.
    assert result["table_totals_checked"] == 1
    assert result["ok"] and result["status"] == "ready_for_review"
    assert result["diagnostics"] == [] and result["content_check_errors"] == []
    assert result["audit"]["issues"] == []


def test_the_cli_prints_the_list(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    source = tmp_path / "draft.md"
    source.write_text(SEEDED, encoding="utf-8")
    code = agent_render.main([str(source), "--output-dir", str(tmp_path / "render-01")])
    printed = json.loads(capsys.readouterr().out)
    assert code == 0 and printed["table_totals"] == [SEEDED_FINDING]
    saved = json.loads((tmp_path / "render-01" / "result.json").read_text(encoding="utf-8"))
    assert saved["table_totals"] == [SEEDED_FINDING] and saved["table_totals_checked"] == 1


def test_the_sample_with_totals_rows_lists_nothing(tmp_path: Path) -> None:
    text = (PROJECT_ROOT / "samples/qa/ib-table-rules.md").read_text(encoding="utf-8")
    result = render(tmp_path, text)
    assert result["ok"] and result["table_totals"] == []
    # Four money columns of the income statement (its growth-rate column has
    # the `percent` role) and three of the second table.
    assert result["table_totals_checked"] == 7


def test_a_document_without_total_rows_is_not_checked(tmp_path: Path) -> None:
    # A row labelled `합계` is no totals row unless the spec lists it.
    text = SEEDED.replace("    total_rows: [4]\n", "")
    result = render(tmp_path, text)
    assert result["ok"] and result["table_totals"] == [] and result["table_totals_checked"] == 0


def test_a_rejected_document_lists_nothing(tmp_path: Path) -> None:
    # A listed row the table does not have is a table spec error.
    result = render(tmp_path, SEEDED.replace("total_rows: [4]", "total_rows: [9]"))
    assert not result["ok"] and result["output"].get("path") is None
    assert result["table_totals"] == [] and result["table_totals_checked"] == 0


def test_a_check_that_fails_never_changes_ok(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def broken(model: object) -> tuple[list, int]:
        raise ValueError("broken check")

    monkeypatch.setattr(document_profiles, "table_totals", broken)
    result = render(tmp_path, SEEDED)
    assert result["ok"] and result["status"] == "ready_for_review"
    assert result["content_check_errors"] == [
        {"check": "table_totals", "code": "ValueError", "message": "broken check"}
    ]
    assert result["table_totals"] == [] and result["table_totals_checked"] == 0


def test_a_term_value_is_read_as_displayed(tmp_path: Path) -> None:
    text = SEEDED.replace("tables:", 'terms:\n  total: "10,500"\ntables:').replace(
        "| 10,500 |", "| {{total}} |"
    )
    result = render(tmp_path, text)
    assert result["ok"] and result["table_totals"] == [SEEDED_FINDING]


# ═══════════════════════════════════════════════════════════════════════════════
# WHICH ROWS ARE ADDED
# ═══════════════════════════════════════════════════════════════════════════════

WITH_SUBTOTALS = (
    "| 가 사업 1 | 100 |\n| 가 사업 2 | 200 |\n| 가 소계 | 300 |\n"
    "| 나 사업 1 | 50 |\n| 나 소계 | 50 |\n| 합계 | {} |"
)
SUBTOTAL_SPEC = "subtotal_rows: [3, 5]\ntotal_rows: [6]"


def test_subtotal_rows_are_not_added(tmp_path: Path) -> None:
    assert totals(tmp_path, document(WITH_SUBTOTALS.format(350), SUBTOTAL_SPEC)) == ([], 1)
    # A total that adds the subtotal rows too is 700.
    found, checked = totals(tmp_path, document(WITH_SUBTOTALS.format(700), SUBTOTAL_SPEC))
    assert checked == 1 and len(found) == 1
    assert (found[0]["sum"], found[0]["rows"], found[0]["subtotals"]) == ("350", [1, 2, 4], False)


def test_subtotals_are_added_when_no_other_row_states_an_amount(tmp_path: Path) -> None:
    rows = "| 가 부문 | |\n| 가 소계 | 300 |\n| 나 부문 | - |\n| 나 소계 | 50 |\n| 합계 | {} |"
    spec = "subtotal_rows: [2, 4]\ntotal_rows: [5]"
    assert totals(tmp_path, document(rows.format(350), spec)) == ([], 1)
    found, checked = totals(tmp_path, document(rows.format(400), spec))
    assert checked == 1
    assert (found[0]["sum"], found[0]["rows"], found[0]["subtotals"]) == ("350", [2, 4], True)


def test_each_totals_row_adds_the_rows_after_the_one_before_it(tmp_path: Path) -> None:
    rows = "| 가 | 1 |\n| 나 | 2 |\n| 상반기 계 | 3 |\n| 다 | 4 |\n| 라 | 5 |\n| 하반기 계 | {} |"
    assert totals(tmp_path, document(rows.format(9), "total_rows: [3, 6]")) == ([], 2)
    # 12 would add the first totals row as well.
    found, checked = totals(tmp_path, document(rows.format(20), "total_rows: [6, 3]"))
    assert checked == 2 and brief(found) == [("mismatch", 6, 2, "9")]
    assert found[0]["rows"] == [4, 5]


def test_the_table_number_counts_every_table(tmp_path: Path) -> None:
    text = (
        "---\nprofile: business-report\ntitle: 시험\ntables:\n  - caption: 첫 표\n"
        "  - total_rows: [2]\n---\n\n## 가\n\n| 구분 | 금액 |\n|---|---|\n| 가 | 1 |\n\n"
        "## 나\n\n| 구분 | 금액 |\n|---|---|\n| 가 | 1 |\n| 합계 | 5 |\n"
    )
    found, _ = totals(tmp_path, text)
    assert [(item["table"], item["caption"], item["heading"]) for item in found] == [
        (2, None, "나")
    ]


def test_the_header_of_a_merged_header_cell_is_the_cell_above(tmp_path: Path) -> None:
    text = document(
        "| ^^ | 2026 | 2027 |\n| 가 | 1 | 2 |\n| 합계 | 5 | 2 |",
        "header_rows: 2\nspans: true\ntotal_rows: [2]",
        header="| 구분 | 실적 | 추정 |",
    )
    found, checked = totals(tmp_path, text)
    assert checked == 2 and [(item["column"], item["header"]) for item in found] == [(2, "2026")]


# ═══════════════════════════════════════════════════════════════════════════════
# HOW A CELL IS READ
# ═══════════════════════════════════════════════════════════════════════════════


@pytest.mark.parametrize(
    ("rows", "expected"),
    [
        # Negative amounts in each written form.
        ("| 가 | 1,000 |\n| 나 | (200) |\n| 합계 | 800 |", []),
        ("| 가 | 1,000 |\n| 나 | △300 |\n| 합계 | 700 |", []),
        ("| 가 | 1,000 |\n| 나 | -100 |\n| 합계 | 900 |", []),
        ("| 가 | 1,000 |\n| 나 | (200) |\n| 합계 | 1,200 |", [("mismatch", 3, 2, "800")]),
        # A dash, a blank and text without digits state nothing.
        ("| 가 | 1,000 |\n| 나 | - |\n| 합계 | 1,000 |", []),
        ("| 가 | 1,000 |\n| 나 | |\n| 합계 | 1,000 |", []),
        ("| 가 | 1,000 |\n| 나 | 해당 없음 |\n| 합계 | 1,000 |", []),
        # `약` and brackets around an indicative figure are read through.
        ("| 가 | 약 1,000 |\n| 나 | [200] |\n| 합계 | 1,200 |", []),
        # Money in different units is added in 원.
        ("| 가 | 10억원 |\n| 나 | 5,000만원 |\n| 합계 | 10.5억원 |", []),
        (
            "| 가 | 10억원 |\n| 나 | 5,000만원 |\n| 합계 | 15억원 |",
            [("mismatch", 3, 2, "1,050,000,000원")],
        ),
    ],
)
def test_amounts_are_read_as_displayed(tmp_path: Path, rows: str, expected: list) -> None:
    found, checked = totals(tmp_path, document(rows))
    assert brief(found) == expected and checked == 1


def test_a_money_mismatch_gives_every_figure_in_won(tmp_path: Path) -> None:
    found, _ = totals(tmp_path, document("| 가 | 10억원 |\n| 나 | 5,000만원 |\n| 합계 | 15억원 |"))
    assert (found[0]["stated"], found[0]["difference"], found[0]["tolerance"]) == (
        "1,500,000,000원",
        "450,000,000원",
        "200,000,000원",  # two numbers added, each within the coarsest step shown (1억원)
    )


@pytest.mark.parametrize(
    ("total", "listed"),
    [
        ("6.9", False),  # 1.2 + 2.3 + 3.4
        ("7.2", False),  # three numbers added: within 3 steps of 0.1
        ("6.6", False),
        ("7.3", True),
        ("6.5", True),
        ("7", False),  # a total shown in whole numbers: within 3 steps of 1
        ("9", False),
        ("10", True),
    ],
)
def test_the_sum_may_differ_by_one_step_for_each_number_added(
    tmp_path: Path, total: str, listed: bool
) -> None:
    rows = f"| 가 | 1.2 |\n| 나 | 2.3 |\n| 다 | 3.4 |\n| 합계 | {total} |"
    found, checked = totals(tmp_path, document(rows, "total_rows: [4]"))
    assert checked == 1 and [item["kind"] for item in found] == ["mismatch"] * listed
    if listed:
        assert found[0]["sum"] == "6.9"
        assert found[0]["tolerance"] == ("3" if "." not in total else "0.3")


@pytest.mark.parametrize(
    ("spec", "header", "rows", "checked"),
    [
        # A ratio is not added: by the column's role, or by the cell's own unit.
        (
            "columns: [text, money, percent]\ntype: financial\ntotal_rows: [3]",
            "| 구분 | 금액 | 증감률 |",
            "| 가 | 100 | 8.3 |\n| 나 | 200 | 7.8 |\n| 합계 | 300 | 16.0 |",
            1,
        ),
        (
            "total_rows: [3]",
            "| 구분 | 금액 | 금리 |",
            "| 가 | 100 | 4.5% |\n| 나 | 200 | 5.0% |\n| 합계 | 300 | 4.83% |",
            1,
        ),
        (
            "total_rows: [3]",
            "| 구분 | 금액 | 가산금리 |",
            "| 가 | 100 | 150bp |\n| 나 | 200 | 180bp |\n| 합계 | 300 | 170bp |",
            1,
        ),
        # Labels and dates by role are not added either; a `number` column is.
        (
            "columns: [text, code, date, number]\ntype: financial\ntotal_rows: [3]",
            "| 구분 | 코드 | 기준일 | 건수 |",
            "| 가 | 101 | 2026 | 3 |\n| 나 | 102 | 2027 | 4 |\n| 합계 | 999 | 2028 | 7 |",
            1,
        ),
    ],
)
def test_ratios_labels_and_dates_are_not_added(
    tmp_path: Path, spec: str, header: str, rows: str, checked: int
) -> None:
    assert totals(tmp_path, document(rows, spec, header=header)) == ([], checked)


def test_merged_cells_state_nothing(tmp_path: Path) -> None:
    spec = "spans: true\ntotal_rows: [3]"
    header = "| 구분 | 내용 | 금액 |"
    # A cell merged into the one above it is not a second 100.
    rows = "| 가 | 본사 | 100 |\n| 나 | 지점 | ^^ |\n| 합계 | << | 100 |"
    assert totals(tmp_path, document(rows, spec, header=header)) == ([], 1)
    wrong = rows.replace("| << | 100 |", "| << | 200 |")
    found, _ = totals(tmp_path, document(wrong, spec, header=header))
    assert brief(found) == [("mismatch", 3, 3, "100")]


@pytest.mark.parametrize(
    ("rows", "at_row", "text", "reason"),
    [
        ("| 가 | 1,000 |\n| 나 | 1,200(E) |\n| 합계 | 2,200 |", 2, "1,200(E)", "not one number"),
        ("| 가 | 1,2 |\n| 나 | 200 |\n| 합계 | 212 |", 1, "1,2", "not one number"),
        (
            "| 가 | 1,000<sup>1</sup> |\n| 나 | 200 |\n| 합계 | 1,200 |",
            1,
            "1,000<sup>1</sup>",
            "not one number",
        ),
        (
            "| 가 | 12개월 |\n| 나 | 200 |\n| 합계 | 212 |",
            1,
            "12개월",
            "not in the unit of the total",
        ),
        (
            "| 가 | 10억원 |\n| 나 | 200 |\n| 합계 | 1,000,000,200 |",
            1,
            "10억원",
            "not in the unit of the total",
        ),
    ],
)
def test_a_cell_that_cannot_be_added_is_listed_and_the_total_is_not_compared(
    tmp_path: Path, rows: str, at_row: int, text: str, reason: str
) -> None:
    found, checked = totals(tmp_path, document(rows))
    assert checked == 0 and len(found) == 1
    finding = found[0]
    assert (finding["kind"], finding["row"], finding["column"]) == ("unreadable", 3, 2)
    assert (finding["at_row"], finding["text"], finding["reason"]) == (at_row, text, reason)


@pytest.mark.parametrize(
    ("rows", "spec", "row", "reason"),
    [
        ("| 합계 | 300 |\n| 가 | 100 |\n| 나 | 200 |", "total_rows: [1]", 1, "no row stands"),
        ("| 가 | 100 |\n| 소계 | 100 |\n| 합계 | 100 |", "total_rows: [2, 3]", 3, "no row stands"),
        (
            "| 가 | 100 |\n| 나 | 200 |\n| 합계 | 해당 없음 |",
            "total_rows: [3]",
            3,
            "states no amount",
        ),
        (
            "| 가 | 100 |\n| 나 | 200 |\n| 합계 (2건) | - |",
            "total_rows: [3]",
            3,
            "states no amount",
        ),
        ("| 가 | |\n| 나 | 미정 |\n| 합계 | 300 |", "total_rows: [3]", 3, "no row above it states"),
    ],
)
def test_a_row_that_cannot_be_a_sum_is_listed(
    tmp_path: Path, rows: str, spec: str, row: int, reason: str
) -> None:
    found, checked = totals(tmp_path, document(rows, spec))
    listed = [item for item in found if item["row"] == row]
    assert [(item["kind"], item["column"], item["header"]) for item in listed] == [
        ("not_a_sum", None, None)
    ]
    assert reason in listed[0]["reason"] and listed[0]["label"].startswith("합계")
    assert checked == (1 if spec == "total_rows: [2, 3]" else 0)


# ═══════════════════════════════════════════════════════════════════════════════
# ROBUSTNESS
# ═══════════════════════════════════════════════════════════════════════════════


def hand_built(rows: list[list[str]], total_rows: list[int]) -> DocumentModel:
    table = Table(
        rows=[TableRow(cells=[TableCell(content=text) for text in row]) for row in rows],
        col_count=max((len(row) for row in rows), default=0),
        total_rows=total_rows,
    )
    return DocumentModel(elements=[Element(ElementType.TABLE, table)])


def test_a_hand_built_model_is_read_without_the_parser() -> None:
    # Rows of different lengths and a listed row the table does not have.
    model = hand_built([["구분", "금액"], ["가", "1"], ["나"], ["합계", "5"]], [3, 9])
    found, checked = table_totals(model)
    assert checked == 1 and brief(found) == [("mismatch", 3, 2, "1")]


def test_a_listed_row_the_table_does_not_have_moves_no_range() -> None:
    # Row -3 is no row: the totals row still adds from row 1, and no row is
    # read from the end of the table (50 would be added).
    rows = [["가", "1"], ["나", "2"], ["합계", "3"], ["다", "50"]]
    assert check_total_rows(rows, [-3, 3, 9]) == ([], 1)


@settings(max_examples=200, deadline=None)
@given(
    rows=st.lists(st.lists(st.one_of(st.none(), st.text(max_size=12)), max_size=4), max_size=8),
    total_rows=st.lists(st.integers(min_value=-2, max_value=12), max_size=4),
    subtotal_rows=st.lists(st.integers(min_value=-2, max_value=12), max_size=4),
    roles=st.lists(st.sampled_from(["text", "money", "percent", "number", "other"]), max_size=4),
)
def test_any_cells_are_read_without_an_error(
    rows: list, total_rows: list[int], subtotal_rows: list[int], roles: list[str]
) -> None:
    findings, checked = check_total_rows(rows, total_rows, subtotal_rows, roles)
    assert checked >= 0
    assert {item["kind"] for item in findings} <= {"mismatch", "not_a_sum", "unreadable"}
    json.dumps(findings)


def test_a_long_table_is_read_in_linear_time() -> None:
    rows = [["가", "1"], ["합계", "1"]] * 100000
    started = time.perf_counter()
    findings, checked = check_total_rows(rows, range(2, 200001, 2))
    assert time.perf_counter() - started < 10
    assert findings == [] and checked == 100000


@pytest.mark.parametrize(
    "case",
    sample_cases(),
    ids=lambda case: case.output_relative.with_suffix("").as_posix().replace("/", "--"),
)
def test_repository_samples_list_nothing(case) -> None:
    model = parse_markdown_file(
        str(PROJECT_ROOT / case.source),
        profile=case.options.profile,
        asset_roots=case.options.asset_roots,
    )
    assert table_totals(model)[0] == []


# ═══════════════════════════════════════════════════════════════════════════════
# NOTE MARKS BESIDE AN AMOUNT (2026-12-10)
# ═══════════════════════════════════════════════════════════════════════════════

NOTE = "\n\n[^1]: 가상 수치.\n"


@pytest.mark.parametrize(
    "rows",
    [
        "| 가 | 1,000 |\n| 나 | 200[^1] |\n| 합계 | 1,200 |",
        "| 가 | 1,000[^1] |\n| 나 | 200 |\n| 합계 | 1,200 |",
        "| 가 | 1,000 |\n| 나 | [^1]200 |\n| 합계 | 1,200 |",
        "| 가 | 1,000 |\n| 나 | 200 [^1] |\n| 합계 | 1,200 |",
        "| 가 | 1,000 |\n| 나 | 200 |\n| 합계 | 1,200[^1] |",
        "| 가 | 1,000 |\n| 나 | (200)[^1] |\n| 합계 | 800[^1] |",
        "| 가 | 1,000 |\n| 나 | **200**[^1] |\n| 합계 | **1,200** |",
    ],
)
def test_a_footnote_mark_is_no_part_of_the_amount(tmp_path: Path, rows: str) -> None:
    # `200[^1]` was read as 2001: the mark's run holds the note's number.
    assert totals(tmp_path, document(rows) + NOTE) == ([], 1)


def test_a_wrong_total_beside_a_footnote_mark_is_listed(tmp_path: Path) -> None:
    # 3,001 is what the rows added up to while the mark was read as a digit.
    rows = "| 가 | 1,000 |\n| 나 | 200[^1] |\n| 합계 | 3,001 |"
    findings, checked = totals(tmp_path, document(rows) + NOTE)
    assert brief(findings) == [("mismatch", 3, 2, "1,200")]
    assert checked == 1  # compared, and found wrong


@pytest.mark.parametrize(
    ("cell", "text"),
    [("400^2^", "400<sup>2</sup>"), ("400~2~", "400<sub>2</sub>")],
)
def test_a_raised_digit_beside_an_amount_is_not_read_into_it(
    tmp_path: Path, cell: str, text: str
) -> None:
    # 400² or 400 with a legacy note mark, never 4002.
    rows = f"| 가 | 1,000 |\n| 나 | {cell} |\n| 합계 | 5,002 |"
    assert brief(totals(tmp_path, document(rows))[0]) == [("unreadable", 3, 2, text)]


def test_a_wholly_raised_amount_is_read_as_before(tmp_path: Path) -> None:
    rows = "| 가 | 1,000 |\n| 나 | ^200^ |\n| 합계 | 1,200 |"
    assert totals(tmp_path, document(rows)) == ([], 1)
