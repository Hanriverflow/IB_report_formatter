"""Fictional external-converter covers; preserve actual body bullets and heading layout."""

from io import BytesIO

import pytest
import yaml
from docx import Document

from converted_md_cleaner import clean_converted_term_sheet
from document_profiles import RenderOptions
from ib_renderer import IBDocumentRenderer
from md_parser import MarkdownParser

NOTICE = (
    "본 자료는 가상의 예시 거래를 설명하기 위해 작성했습니다. 표시된 금액과 일정은 테스트용이며 "
    "실제 거래 또는 금융 제공을 약속하지 않습니다. 확정 조건은 별도의 검토와 합의에 따릅니다."
)
TABLE = "| 구 분 | 내 용 |\n|---|---|\n| 거래개요 | • 가상 회사의 발행 조건<br>- 추가 설명 |\n"


def split_result(source: str) -> tuple[dict, str, list[str]]:
    cleaned, report = clean_converted_term_sheet(source)
    _, front, body = cleaned.split("---\n", 2)
    return yaml.safe_load(front), body, report.lines()


def test_verified_exporter_outline_and_heading_date_are_removed_from_cover() -> None:
    source = (
        "[포맷: HWP | 페이지: 4 | 제목: 예시 | 작성자: 작성팀]\n"
        "📑 문서 구조:\n- 가상 회사의 조달 조건\n- Term Sheet\n    - 2027. 03. 15\n\n"
        "Strictly Confidential\n\n# 가상 회사의 조달 조건\n\n# Term Sheet\n\n"
        f"### 2027. 03. 15\n\n![image](logo.png)\n\n{NOTICE}\n\n1. 개요\n\n{TABLE}"
    )
    front, body, notes = split_result(source)
    assert front["title"] == "가상 회사의 조달 조건"
    assert front["subtitle"] == "Term Sheet"
    assert front["date"] == "2027. 03. 15"
    assert front["disclaimer"] == NOTICE
    assert "포맷:" not in body and "문서 구조:" not in body and "logo.png" not in body
    assert "## 1. 개요" in body and TABLE in body
    assert any("line 1: removed external converter metadata" in note for note in notes)
    assert any("lines 2-5: removed verified converter outline" in note for note in notes)
    assert any("line 13: frontmatter date" in note for note in notes)


def test_plain_title_term_sheet_date_sequence_is_a_cover() -> None:
    source = (
        "[포맷: DOCX | 작성자: 작성팀]\n\nStrictly Confidential\n\n"
        "가나다 주식회사 발행 조건\n\nTerm Sheet\n\n2027. 03.\n\n작성 기관\n\n"
        f"{NOTICE}\n\n1. 개요\n\n{TABLE}"
    )
    front, body, _ = split_result(source)
    assert front["title"] == "가나다 주식회사 발행 조건"
    assert front["subtitle"] == "Term Sheet"
    assert front["date"] == "2027. 03."
    assert "prepared_by" not in front
    assert "작성 기관" in body and TABLE in body


def test_numbered_diagram_caption_becomes_chapter_before_standalone_image() -> None:
    source = "2. 금융 구조\n\n![구조도](diagram.png)\n\n① 첫 번째 흐름\n"
    _, body, notes = split_result(source)
    assert "## 2. 금융 구조\n" in body
    assert "![구조도](diagram.png)" in body and "① 첫 번째 흐름" in body
    assert any("numbered line before an image" in note for note in notes)


@pytest.mark.parametrize(
    "source",
    [
        "[포맷: 사용자 정의 | 작성자: 사람]\n\n## 1. 개요\n",
        "설명\n\n[포맷: DOCX | 작성자: 사람]\n\n## 1. 개요\n",
        "```\n[포맷: DOCX | 작성자: 사람]\n```\n\n## 1. 개요\n",
        "    [포맷: DOCX | 작성자: 사람]\n\n## 1. 개요\n",
        "문서 구조:\n- 유일한 내용\n\n## 1. 개요\n",
        "가상 제목\n\nTerm Sheet\n\n본문 설명\n\n## 1. 개요\n",
        "가상 제목\n\nTerm Sheet\n\n2027. 03.\n",  # no real chapter
        "1. 본문 항목\n\n  ![그림](figure.png)\n",
    ],
)
def test_unverified_preamble_and_unanchored_titles_stay(source: str) -> None:
    _, body, _ = split_result(source)
    assert source in body


def test_outline_with_unmatched_items_is_kept_and_reported() -> None:
    source = (
        "[포맷: HWP | 페이지: 2]\n📑 문서 구조:\n- 실제 제목\n- 중요한 독립 설명\n\n"
        "# 실제 제목\n\n## 1. 개요\n"
    )
    _, body, notes = split_result(source)
    assert "문서 구조:\n- 실제 제목\n- 중요한 독립 설명" in body
    assert any("kept converter outline" in note for note in notes)


def test_a_heading_hidden_in_an_html_comment_does_not_verify_an_outline() -> None:
    source = (
        "[포맷: DOCX | 작성자: 팀]\n문서 구조:\n- 유일한 안내\n\n"
        "<!--\n# 유일한 안내\n-->\n\n## 1. 본문\n"
    )
    _, body, notes = split_result(source)
    assert "문서 구조:\n- 유일한 안내" in body
    assert any("kept converter outline" in note for note in notes)


@pytest.mark.parametrize(
    "comment",
    [
        "<!--\n# 가려진 제목\n-->",
        "<!-- 첫 주석 --> <!-- 두 번째\n# 가려진 제목\n-->",
        "일반 문장 <!--\n# 가려진 제목\n-->",
    ],
)
def test_commented_cover_content_is_preserved_and_never_promoted(comment: str) -> None:
    source = f"{comment}\n\n# 실제 제목\n\n## 1. 개요\n"
    front, body, _ = split_result(source)
    assert front["title"] == "실제 제목"
    assert comment in body
    assert "가려진 제목" not in str(front)


def test_headings_and_table_headers_have_no_list_bullets_but_body_markers_remain() -> None:
    source = (
        f"# 가상 발행 조건\n\n# Term Sheet\n\n### 2027. 03. 15\n\n{NOTICE}\n\n1. 개요\n\n{TABLE}"
    )
    cleaned, _ = clean_converted_term_sheet(source)
    cleaned = cleaned.replace(
        "profile: term-sheet\n", "profile: term-sheet\nprepared_by: 라마바 연구팀\n", 1
    )
    model = MarkdownParser().parse(cleaned)
    doc = IBDocumentRenderer(options=RenderOptions(strict=True)).render(model)
    buf = BytesIO()
    doc.save(buf)
    reopened = Document(BytesIO(buf.getvalue()))
    heading = next(p for p in reopened.paragraphs if p.text == "1. 개요")
    header = reopened.tables[0].cell(0, 0).paragraphs[0]
    for paragraph in (heading, header):
        assert not paragraph._p.xpath("./w:pPr/w:numPr")
        assert not paragraph.text.startswith(("•", "■", "▪"))
    assert heading.style.paragraph_format.keep_with_next
    assert header.paragraph_format.keep_with_next
    body_texts = [p.text for p in reopened.tables[0].cell(1, 1).paragraphs]
    assert body_texts == ["• 가상 회사의 발행 조건", "- 추가 설명"]
    assert not any("문서 구조" in p.text for p in reopened.paragraphs)
