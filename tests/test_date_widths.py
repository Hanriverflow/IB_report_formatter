"""A spaced date keeps its column wide enough to stay on one line (hangeul-gosu H2).

Word breaks a line at any space, so `2026. 12. 31.` in a narrow table column
was split between its numbers. The characters stay as written (owner decision
HD1, 2026-12-09); the column gets room for its widest date instead. A table
without such a date is drawn exactly as before.
"""

from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn

from converters import get_default_registry
from document_model import Table, TableCell, TableRow
from ib_render_tables import TableRenderer
from render_styles import STYLE
from scripts.sample_corpus import PROJECT_ROOT

# The table of the review (§H2): the period of row B was drawn on three lines.
REVIEW = """---
profile: business-report
title: 트랜치별 조건
---

| 구분 | 인출일 | 만기일 | 상환 방식 | 금리 | 비고 |
|---|---|---|---|---|---|
| 트랜치 A | 2026. 3. 2. | 2027. 12. 31. | 만기 일시 상환 | 연 4.50% | 분기 이자 지급 |
| 트랜치 B | 2026. 3. 2.~2026. 12. 31. | 2028. 11. 30. | 분할 상환 | 연 4.75% | 월 이자 지급 |
| 트랜치 C | 2026. 11. 30. | 2029. 12. 31. | 만기 일시 상환 | 연 5.10% | 기한이익 상실 조항 적용 |
"""

PERIOD = "2026. 3. 2.~2026. 12. 31."
EMUS_PER_INCH = 914400
TWIPS_PER_INCH = 1440


def render(tmp_path: Path, text: str, profile: str | None = None):
    tmp_path.mkdir(parents=True, exist_ok=True)
    source = tmp_path / "draft.md"
    source.write_text(text, encoding="utf-8")
    registry = get_default_registry()
    model = registry.convert(source, profile=profile)
    saved = registry.convert(
        model, output_format="docx", output_path=tmp_path / "out.docx", strict=True, profile=profile
    )
    return Document(str(saved))


def grid_inches(document, index: int = 0) -> list[float]:
    """The column widths of a table's grid, in inches."""
    grid = document.tables[index]._tbl.find(qn("w:tblGrid"))
    return [int(column.get(qn("w:w"))) / TWIPS_PER_INCH for column in grid]


def table(*rows: list[str], header_rows: int = 1) -> Table:
    return Table(
        rows=[
            TableRow(cells=[TableCell(content=text) for text in row], is_header=index < header_rows)
            for index, row in enumerate(rows)
        ],
        col_count=len(rows[0]),
        header_rows=header_rows,
    )


def date_widths(model_table: Table, available: float = 6.5) -> list[float] | None:
    return TableRenderer(Document())._date_widths(model_table, available)


def width(text: str, bold: bool = False) -> float:
    size = STYLE.TABLE_HEADER_SIZE if bold else STYLE.TABLE_BODY_SIZE
    return TableRenderer._date_width(text, size.pt) * (1.1 if bold else 1.0)


# ═══════════════════════════════════════════════════════════════════════════════
# THE RENDERED TABLE
# ═══════════════════════════════════════════════════════════════════════════════


def test_the_review_table_gives_the_period_room_for_one_line(tmp_path: Path) -> None:
    document = render(tmp_path, REVIEW)
    widths = grid_inches(document)
    assert widths[1] >= width(PERIOD) - 0.001
    assert widths[2] >= width("2028. 11. 30.") - 0.001
    # The table still fills the line: the other columns give the room up.
    assert sum(widths) == pytest.approx(6.69, abs=0.02)
    assert all(column >= TableRenderer._MIN_COLUMN_WIDTH_INCHES - 0.001 for column in widths)
    # Every cell of a column has the column's width.
    for row in document.tables[0].rows:
        cells = [cell.width / EMUS_PER_INCH for cell in row.cells]
        assert cells == pytest.approx(widths, abs=0.001)


def test_the_characters_stay_as_written(tmp_path: Path) -> None:
    document = render(tmp_path, REVIEW)
    cell = document.tables[0].rows[2].cells[1]
    assert cell.text == PERIOD and "\u00a0" not in cell.text
    assert [paragraph.text for paragraph in cell.paragraphs] == [PERIOD]


@pytest.mark.parametrize(
    "text",
    [
        REVIEW.replace(". ", "."),  # dates without spaces: one word each
        REVIEW.replace(PERIOD, "수시"),  # single dates fit their columns already
        REVIEW.replace("2026. 3. 2.", "미정").replace(PERIOD, "수시").replace(". ", "."),
    ],
)
def test_a_table_whose_dates_fit_is_drawn_as_before(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, text: str
) -> None:
    document = render(tmp_path / "now", text)
    monkeypatch.setattr(TableRenderer, "_date_widths", lambda self, table, available: None)
    before = render(tmp_path / "before", text)
    assert document.tables[0]._tbl.xml == before.tables[0]._tbl.xml


def test_the_review_table_was_drawn_narrower_before(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    # The control for the tests above: without the requirement the period's
    # column is too narrow for it.
    monkeypatch.setattr(TableRenderer, "_date_widths", lambda self, table, available: None)
    assert grid_inches(render(tmp_path, REVIEW))[1] < width(PERIOD) - 0.5


def test_a_term_sheet_table_gives_its_dates_room(tmp_path: Path) -> None:
    # Too much text for every cell line to fit side by side, so the widths
    # come from the content estimate, which now requires room for the period.
    long = "본 표의 조건은 가상이며 인출 선행조건이 충족된 날에 한하여 적용한다"
    house = PROJECT_ROOT / "samples/distribution/minimal-house.yaml"
    (tmp_path / "minimal-house.yaml").write_bytes(house.read_bytes())
    text = (
        "---\nprofile: term-sheet\ntitle: 가상 대출 조건\nhouse: minimal-house.yaml\n---\n\n"
        "## 1. 조건\n\n| 구분 | 인출 기간 | 조건 | 비고 |\n|---|---|---|---|\n"
        f"| 트랜치 A | {PERIOD} | {long} | {long} |\n| 트랜치 B | 2027. 1. 4. | {long} | {long} |\n"
    )
    document = render(tmp_path, text)
    index = next(
        number for number, word_table in enumerate(document.tables) if PERIOD in word_table._tbl.xml
    )
    word_table = document.tables[index]
    size = next(
        run.font.size.pt
        for row in word_table.rows
        for run in row.cells[1].paragraphs[0].runs
        if PERIOD in run.text
    )
    assert grid_inches(document, index)[1] >= TableRenderer._date_width(PERIOD, size) - 0.001


# ═══════════════════════════════════════════════════════════════════════════════
# WHICH DATES NEED ROOM
# ═══════════════════════════════════════════════════════════════════════════════


@pytest.mark.parametrize(
    ("text", "measured"),
    [
        ("2026. 12. 31.", "2026. 12. 31."),
        ("2026. 12.", "2026. 12."),
        ("2026. 12. 31", "2026. 12. 31"),
        ("2026. 3. 2.(월)", "2026. 3. 2.(월)"),
        ("기준일 2026. 12. 31. 현재", "2026. 12. 31."),
        (PERIOD, PERIOD),
        ("2026. 3. 2.(월)~12. 31.(목)", "2026. 3. 2.(월)~12. 31.(목)"),
        ("2026.\u00a012.\u00a031.", "2026.\u00a012.\u00a031."),
        # A tilde with a space beside it lets Word break between the two dates.
        ("2026. 3. 2. ~ 2026. 12. 31.", "2026. 12. 31."),
        ("2026. 3. 2.~ 2026. 12. 31.", "2026. 12. 31."),
    ],
)
def test_a_spaced_date_is_measured_whole(text: str, measured: str) -> None:
    assert date_widths(table(["구분", "일자"], ["가", text])) == pytest.approx([0, width(measured)])


@pytest.mark.parametrize(
    "text",
    [
        "2026.12.31.",  # no space: one word already
        "2026.12",
        "2026",
        "1,234. 5",
        "12. 31.",  # no year: an item number as likely as a date
        "버전 2026.1. 배포",
        "3. 2026년",
        "",
    ],
)
def test_text_that_is_no_spaced_date_requires_nothing(text: str) -> None:
    assert date_widths(table(["구분", "일자"], ["가", text])) is None


def test_a_header_date_is_measured_bold() -> None:
    widths = date_widths(table(["구분", "2026. 12. 31. 기준"], ["가", "100"]))
    assert widths == pytest.approx([0, width("2026. 12. 31.", bold=True)])
    assert width("2026. 12. 31.", bold=True) > width("2026. 12. 31.")


def test_merged_cells_require_nothing() -> None:
    merged = table(["구분", "기간", "비고"], ["가", PERIOD, "x"], ["나", "2026. 1. 2.", "y"])
    merged.rows[1].cells[2].merge = "left"  # the period spans two columns
    merged.rows[2].cells[1].merge = "up"
    assert date_widths(merged) is None


def test_single_dates_get_room_when_the_section_cannot_hold_the_periods() -> None:
    row = ["가", PERIOD, PERIOD, PERIOD, PERIOD]
    widths = date_widths(table(["구분", "1", "2", "3", "4"], row), available=6.5)
    assert widths == pytest.approx([0, *[width("2026. 12. 31.")] * 4])
    # With room for the periods they are measured whole.
    wide = date_widths(table(["구분", "1", "2", "3", "4"], row), available=9.5)
    assert wide == pytest.approx([0, *[width(PERIOD)] * 4])


def test_nothing_is_required_when_the_section_cannot_hold_the_dates(tmp_path: Path) -> None:
    dates = ["2026. 12. 31."] * 8
    assert date_widths(table([str(index) for index in range(8)], dates), available=6.5) is None
    header = "| " + " | ".join(f"열{index}" for index in range(8)) + " |\n" + "|---" * 8 + "|\n"
    body = "| " + " | ".join(dates) + " |\n"
    document = render(
        tmp_path, "---\nprofile: business-report\ntitle: 시험\n---\n\n" + header + body
    )
    plain = render(
        tmp_path / "plain",
        "---\nprofile: business-report\ntitle: 시험\n---\n\n" + header + body.replace(". ", "."),
    )
    assert grid_inches(document) == pytest.approx(grid_inches(plain), abs=0.001)


# ═══════════════════════════════════════════════════════════════════════════════
# THE WIDTH ESTIMATE
# ═══════════════════════════════════════════════════════════════════════════════

KOREAN_FONTS = ["malgun.ttf", "batang.ttc", "gulim.ttc"]
FONTS = [*KOREAN_FONTS, "calibri.ttf", "arial.ttf", "times.ttf"]


@pytest.mark.parametrize("font_file", FONTS)
@pytest.mark.parametrize(
    "text", [PERIOD, "2026. 12. 31.", "2026. 3. 2.(월)~12. 31.(목)", "2028. 11. 30.", "2026. 1."]
)
def test_the_estimate_is_no_narrower_than_the_font_draws(font_file: str, text: str) -> None:
    image_font = pytest.importorskip("PIL.ImageFont")
    path = Path("C:/Windows/Fonts") / font_file
    if not path.exists():
        pytest.skip(f"{font_file} is not installed")
    drawn = image_font.truetype(str(path), 1000).getlength(text) / 1000  # ems
    size = STYLE.TABLE_BODY_SIZE.pt
    estimated = (width(text) - TableRenderer._CELL_MARGINS_INCHES) * 72 / size
    assert drawn <= estimated
    if font_file in KOREAN_FONTS or text.isascii():
        # A font without Hangul draws nothing for a weekday: no upper bound there.
        assert estimated <= drawn * 1.25
