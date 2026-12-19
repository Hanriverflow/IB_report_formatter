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
def test_a_loose_list_continues_by_its_next_number(profile: str) -> None:
    source = "1. 공급계약 갱신 조건을 서면으로 확인한다.\n\n2. 환경 실사 보고서 수령\n\n3. 담보 설정 완료\n"
    assert _kinds(source, profile) == [ITEM, ITEM, ITEM]


def test_a_loose_list_continues_after_its_sub_items() -> None:
    source = (
        "1. 공급계약 갱신 조건을 서면으로 확인한다.\n"
        "    1. 하위 조건 하나\n"
        "    - 하위 조건 둘\n"
        "\n"
        "2. 환경 실사 보고서 수령\n"
    )
    assert _kinds(source) == [ITEM, ITEM, ElementType.BULLET_LIST, ITEM]


def test_a_short_numbered_line_that_does_not_continue_the_list_is_a_heading() -> None:
    # After a blank line only the next number continues a list.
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
