"""Ordinary Markdown in an IB report: numbered lists, callouts with breaks and lists."""

from io import BytesIO
from pathlib import Path

import pytest
from docx import Document

from document_model import ElementType
from document_profiles import RenderOptions
from ib_renderer import IBDocumentRenderer
from md_parser import MarkdownParser, parse_markdown_file

IB_PROFILES = ["ib-report", "ib-memo"]
GENERAL_PROFILES = ["plain", "business-report", "meeting-minutes", "office-letter"]
HEADING = ElementType.NUMBERED_HEADING
ITEM = ElementType.NUMBERED_LIST


def _kinds(source: str, profile: str = "ib-report") -> list[ElementType]:
    return [e.element_type for e in MarkdownParser(profile=profile).parse(source).elements]


def _rendered(tmp_path: Path, source: str) -> list[tuple[str, str]]:
    """Style name and text of every shown paragraph of the saved document."""
    path = tmp_path / "report.md"
    path.write_text(source, encoding="utf-8")
    model = parse_markdown_file(str(path))
    document = IBDocumentRenderer(options=RenderOptions(strict=True)).render(model)
    stream = BytesIO()
    document.save(stream)
    saved = Document(BytesIO(stream.getvalue()))
    return [(p.style.name, p.text) for p in saved.paragraphs if p.text.strip()]


# ═══════════════════════════════════════════════════════════════════════════════
# A NUMBERED LIST IS A LIST
# ═══════════════════════════════════════════════════════════════════════════════

SHORT_ITEMS = "담보는 다음 세 가지다.\n\n1. 가상회사 주식 근질권\n2. 차주 예금계좌 근질권\n3. 이자유보계좌 근질권\n"


@pytest.mark.parametrize("profile", IB_PROFILES)
def test_adjacent_short_numbered_lines_are_one_list(profile: str) -> None:
    assert _kinds(SHORT_ITEMS, profile) == [ElementType.PARAGRAPH, ITEM, ITEM, ITEM]


@pytest.mark.parametrize("profile", IB_PROFILES)
def test_a_short_item_after_a_sentence_item_is_a_list_item(profile: str) -> None:
    source = "1. 공급계약 갱신 조건을 서면으로 확인한다.\n2. 환경 실사 보고서 수령\n"
    assert _kinds(source, profile) == [ITEM, ITEM]


@pytest.mark.parametrize("profile", IB_PROFILES)
def test_indented_short_numbered_lines_are_sub_items(profile: str) -> None:
    source = (
        "1. 공급계약의 갱신 조건을 서면으로 확인한다.\n"
        "    1. 하위 조건 하나\n"
        "    2. 하위 조건 둘\n"
        "2. 환경 실사 보고서를 수령한다.\n"
    )
    model = MarkdownParser(profile=profile).parse(source)
    assert [e.element_type for e in model.elements] == [ITEM, ITEM, ITEM, ITEM]
    levels = [e.content[1].indent_level for e in model.elements]
    assert levels[0] == levels[3] == 0
    assert levels[1] == levels[2] > 0


def test_a_lone_indented_short_numbered_line_is_a_list_item() -> None:
    assert _kinds("본문이다.\n\n  1. 하위 조건 하나\n\n본문이다.\n") == [
        ElementType.PARAGRAPH,
        ITEM,
        ElementType.PARAGRAPH,
    ]


@pytest.mark.parametrize("profile", IB_PROFILES)
def test_a_numbered_chapter_after_a_list_that_ends_one_below_its_number_is_a_heading(
    profile: str,
) -> None:
    # A chapter set apart by blank lines cannot be told from a loose list's next
    # item, so it keeps the reading it had: a legacy chapter stays in the contents.
    source = (
        "2. 투자 구조\n\n"
        "1. 선순위 대출은 가상은행이 주선합니다.\n"
        "2. 중순위 대출은 가상캐피탈이 인수합니다.\n\n"
        "3. 리스크 요인\n\n"
        "본문이다.\n"
    )
    assert _kinds(source, profile) == [HEADING, ITEM, ITEM, HEADING, ElementType.PARAGRAPH]
    source = "1. 개요\n\n본문:\n\n1. 가상 거래의 구조를 설명합니다.\n\n2. 투자 구조\n"
    assert _kinds(source, profile) == [HEADING, ElementType.PARAGRAPH, ITEM, HEADING]


def test_a_loose_list_s_short_later_items_are_still_headings() -> None:
    # The known limit of that choice: write a loose list without blank lines.
    source = "1. 공급계약 갱신 조건을 서면으로 확인한다.\n\n2. 환경 실사 보고서 수령\n\n3. 담보 설정 완료\n"
    assert _kinds(source) == [ITEM, HEADING, HEADING]
    source = (
        "1. 공급계약 갱신 조건을 서면으로 확인한다.\n"
        "    1. 하위 조건 하나\n"
        "    - 하위 조건 둘\n"
        "\n"
        "2. 환경 실사 보고서 수령\n"
    )
    assert _kinds(source) == [ITEM, ITEM, ElementType.BULLET_LIST, HEADING]


def test_a_short_numbered_line_with_an_indented_numbered_line_right_below_is_a_list_item() -> None:
    assert _kinds("1. 투자 개요\n   1. 세부 사항 하나\n") == [ITEM, ITEM]


def test_a_short_numbered_line_after_a_blank_line_is_a_heading() -> None:
    source = "1. 공급계약 갱신 조건을 서면으로 확인한다.\n\n5. 별첨 목록\n\n본문이다.\n"
    assert _kinds(source) == [ITEM, HEADING, ElementType.PARAGRAPH]
    # A list item of another kind before the line starts no numbered list.
    assert _kinds("- 가상 항목이다.\n\n1. 개요\n") == [ElementType.BULLET_LIST, HEADING]


@pytest.mark.parametrize("profile", IB_PROFILES)
def test_a_lone_short_numbered_line_is_still_a_heading(profile: str) -> None:
    source = "1. 개요\n\n본문이다.\n\n2. 거래 구조\n\n본문이다.\n\n3. 결론\n본문이다.\n"
    model = MarkdownParser(profile=profile).parse(source)
    assert [e.element_type for e in model.elements] == [
        HEADING,
        ElementType.PARAGRAPH,
        HEADING,
        ElementType.PARAGRAPH,
        HEADING,
        ElementType.PARAGRAPH,
    ]
    assert [e.content.level for e in model.elements if e.element_type == HEADING] == [2, 2, 2]


def test_lone_short_numbered_lines_apart_are_still_headings() -> None:
    assert _kinds("1. 개요\n\n2. 거래 구조\n\n3. 결론\n") == [HEADING, HEADING, HEADING]


@pytest.mark.parametrize("profile", IB_PROFILES)
def test_bold_numbered_headings_are_unchanged(profile: str) -> None:
    model = MarkdownParser(profile=profile).parse("**1. 개요**\n**2. 거래 구조**\n\n**3. 결론**\n")
    assert [e.element_type for e in model.elements] == [HEADING, HEADING, HEADING]
    assert [e.content.level for e in model.elements] == [1, 1, 1]


@pytest.mark.parametrize("profile", GENERAL_PROFILES)
@pytest.mark.parametrize(
    "source",
    [
        SHORT_ITEMS,
        "1. 개요\n\n본문이다.\n",
        "1. 공급계약 갱신 조건을 서면으로 확인한다.\n\n2. 환경 실사 보고서 수령\n",
    ],
)
def test_general_profiles_never_read_a_numbered_line_as_a_heading(
    profile: str, source: str
) -> None:
    kinds = _kinds(source, profile)
    assert HEADING not in kinds
    assert kinds.count(ITEM) == source.count(". ")


def test_numbered_lists_are_drawn_as_list_items_and_stay_out_of_the_contents(
    tmp_path: Path,
) -> None:
    source = (
        "---\nprofile: ib-report\ntitle: 가상 보고서\ncompany: 가상증권㈜\n"
        "layout: {cover: false, disclaimer: false}\n---\n"
        "# 1. 담보\n\n" + SHORT_ITEMS + "\n인출 선행조건은 다음과 같다.\n\n"
        "1. 공급계약 갱신 조건을 서면으로 확인한다.\n"
        "    1. 하위 조건 하나\n"
        "2. 환경 실사 보고서 수령\n"
    )
    shown = _rendered(tmp_path, source)
    items = [
        "1. 가상회사 주식 근질권",
        "2. 차주 예금계좌 근질권",
        "3. 이자유보계좌 근질권",
        "1. 공급계약 갱신 조건을 서면으로 확인한다.",
        "1. 하위 조건 하나",
        "2. 환경 실사 보고서 수령",
    ]
    # Each item is drawn once, as a list paragraph: a heading is drawn again
    # in the contents.
    assert [(style, text) for style, text in shown if text in items] == [
        ("IB Body", text) for text in items
    ]
    assert [text for style, text in shown if style.startswith("Heading")] == ["1. 담보"]


# ═══════════════════════════════════════════════════════════════════════════════
# A CALLOUT MAY HOLD A BLANK QUOTE LINE AND LIST LINES
# ═══════════════════════════════════════════════════════════════════════════════

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
CALLOUT = (
    "> [요약] 조건부 승인 의견으로 상정합니다.\n"
    ">\n"
    "> - 선순위 차입금은 EBITDA의 2.61배입니다.\n"
    "> - 이자보상배율은 5.05배입니다.[^1]\n"
    ">\n"
    "> 둘째 문단입니다.\n"
    "\n"
    "[^1]: 가상 각주.\n"
)
CALLOUT_BODY = (
    "조건부 승인 의견으로 상정합니다.\n"
    "- 선순위 차입금은 EBITDA의 2.61배입니다.\n"
    "- 이자보상배율은 5.05배입니다.\n"
    "둘째 문단입니다."
)


def _quotes(source: str, profile: str = "ib-report") -> list[tuple[str, str]]:
    """Title and text of every callout, after checking that nothing else was read."""
    model = MarkdownParser(profile=profile).parse(source)
    assert {e.element_type for e in model.elements} == {ElementType.BLOCKQUOTE}
    return [(e.content.title, e.content.text) for e in model.elements]


def _saved(source: str, profile: str = "ib-report", front: str = ""):
    model = MarkdownParser(profile=profile).parse(front + source)
    document = IBDocumentRenderer(
        options=RenderOptions(profile=profile, strict=True, include_cover=False, include_toc=False)
    ).render(model)
    stream = BytesIO()
    document.save(stream)
    return Document(BytesIO(stream.getvalue()))


def _boxes(document) -> list[list[str]]:
    """The paragraph texts of every callout box, a line break shown as a newline."""
    return [
        [paragraph.text for paragraph in table.rows[0].cells[0].paragraphs]
        for table in document.tables
    ]


@pytest.mark.parametrize("profile", ["ib-report", "ib-memo", "plain"])
def test_a_callout_with_a_blank_quote_line_and_bullets_is_one_box(profile: str) -> None:
    document = _saved(CALLOUT, profile)
    assert _boxes(document) == [["▶ 요약", CALLOUT_BODY]]
    assert [p.text for p in document.paragraphs if ">" in p.text] == []
    # The footnote mark inside the box is a native footnote reference.
    cell = document.tables[0].rows[0].cells[0]
    assert len(list(cell._tc.iter(f"{W}footnoteReference"))) == 1


def test_a_blank_quote_line_breaks_the_line_and_plain_lines_still_join() -> None:
    assert _quotes("> 첫 문단의 첫 줄\n> 첫 문단의 둘째 줄\n>\n>   \n> 둘째 문단\n") == [
        ("KEY INSIGHT", "첫 문단의 첫 줄 첫 문단의 둘째 줄\n둘째 문단")
    ]


@pytest.mark.parametrize("marker", ["-", "*", "+", "1.", "2."])
def test_a_quote_line_that_starts_a_list_item_starts_on_a_new_line(marker: str) -> None:
    source = f"> [참고] 조건은 다음과 같다.\n> {marker} 가상 항목 하나\n> 이어지는 줄\n"
    assert _quotes(source) == [
        ("참고", f"조건은 다음과 같다.\n{marker} 가상 항목 하나 이어지는 줄")
    ]


def test_a_blank_quote_line_at_the_end_is_taken_with_the_quote() -> None:
    model = MarkdownParser(profile="ib-report").parse("> 가상 인용문\n>\n>\n\n본문이다.\n")
    assert [e.element_type for e in model.elements] == [
        ElementType.BLOCKQUOTE,
        ElementType.PARAGRAPH,
    ]
    assert model.elements[0].content.text == "가상 인용문"
    assert model.elements[1].content.text == "본문이다."


def test_a_labelled_line_after_a_blank_quote_line_starts_a_new_callout() -> None:
    assert _quotes("> [요약] 하나\n>\n> [주의] 둘\n> 셋\n") == [("요약", "하나"), ("주의", "둘 셋")]
    # Without the blank quote line the label is text of the same callout, as before.
    assert _quotes("> [요약] 하나\n> [주의] 둘\n") == [("요약", "하나 [주의] 둘")]


@pytest.mark.parametrize(
    ("source", "shown"),
    [
        (">\n\n본문이다.\n", [">", "본문이다."]),
        (">\n> 가상 인용문\n", [">"]),
        (">본문이다.\n", [">본문이다."]),
        ("본문이다.\n>\n", ["본문이다. >"]),
    ],
)
def test_a_bare_quote_mark_outside_a_quote_reads_as_before(source: str, shown: list[str]) -> None:
    model = MarkdownParser(profile="ib-report").parse(source)
    paragraphs = [e.content.text for e in model.elements if e.element_type == ElementType.PARAGRAPH]
    assert paragraphs == shown


def test_an_escaped_reference_after_a_break_stays_text(tmp_path: Path) -> None:
    path = tmp_path / "report.md"
    path.write_text(
        "---\nprofile: ib-report\ntitle: 가상 보고서\ncompany: 가상증권㈜\n"
        "layout: {cover: false, toc: false, disclaimer: false}\n"
        "tables:\n  - id: tbl-x\n    caption: 가상 표\n---\n"
        "> [참고] 첫 문단 \\@tbl-x 하나\n>\n> - 표는 @tbl-x 이고 주소는 \\@tbl-x 이다\n\n"
        "| 구분 | 값 |\n|---|---|\n| 가 | 1 |\n",
        encoding="utf-8",
    )
    model = parse_markdown_file(str(path))
    assert model.warnings == []
    document = IBDocumentRenderer(options=RenderOptions(strict=True)).render(model)
    cell = document.tables[0].rows[0].cells[0]
    instructions = [node.text.strip() for node in cell._tc.iter(f"{W}instrText")]
    assert instructions == ["REF _Ref_tbl_x \\h \\* CHARFORMAT"]
    shown = "".join(node.text or "" for node in cell._tc.iter(f"{W}t"))
    assert shown.count("@tbl-x") == 2


def test_escapes_and_html_breaks_read_once_beside_the_new_breaks() -> None:
    source = "> 첫 \\*별\\* 줄\n> - 둘<br>셋\n>\n> 넷 \\[주의\\]\n"
    assert _boxes(_saved(source)) == [["▌ KEY INSIGHT", "첫 *별* 줄\n- 둘\n셋\n넷 [주의]"]]


def test_term_values_keep_their_runs_after_a_break() -> None:
    front = '---\nterms:\n  amount: "500억원"\n  tenor: "3년"\n---\n'
    model = MarkdownParser(profile="ib-report").parse(
        front + "> [참고] 금액 {{amount}}\n>\n> - 만기 {{tenor}}\n"
    )
    quote = model.elements[0].content
    assert quote.text == "금액 500억원\n- 만기 3년"
    assert [(run.text, run.term_key) for run in quote.runs] == [
        ("금액 ", None),
        ("500억원", "amount"),
        ("\n- 만기 ", None),
        ("3년", "tenor"),
    ]
