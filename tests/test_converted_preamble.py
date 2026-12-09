"""Fictional external-converter covers; preserve actual body bullets and heading layout."""

from io import BytesIO

import pytest
import yaml
from docx import Document
from docx.document import Document as DocxDocument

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


# ── Review fixes (2026-12-08) ───────────────────────────────────────────────


def test_comment_line_ranges_follow_the_parser() -> None:
    lines = [
        "| H |",
        "|---|",
        "| A | <!--",
        "# Hidden",
        "-->",
        "",
        "# Cover",
        "`<!--` code",
        "    <!-- x",
        "# Also",
        "-->",
        "\\<!-- escaped",
        "```",
        "<!-- fenced",
        "```",
    ]
    assert MarkdownParser.comment_line_ranges(lines) == [(2, 5), (8, 11)]


@pytest.mark.parametrize(
    "hidden",
    [
        "| H |\n|---|\n| A | <!--\n# 가려진 제목\n-->",  # opened in a pipe row
        "    <!-- 들여 쓴 주석\n# 가려진 제목\n-->",  # opened on an indented line
    ],
)
def test_a_comment_opened_inside_another_block_keeps_every_line_it_hides(hidden: str) -> None:
    source = f"{hidden}\n\n# 실제 제목\n\n## 1. 개요\n"
    assert "가려진 제목" not in str(MarkdownParser(profile="plain").parse(source).elements)
    front, body, notes = split_result(source)
    assert front["title"] == "실제 제목"
    assert hidden in body
    assert "가려진 제목" not in str(front)
    last = hidden.count("\n") + 1
    assert any(note.startswith(f"lines 1-{last}: kept a HTML comment block") for note in notes)
    assert (
        clean_converted_term_sheet(clean_converted_term_sheet(source)[0])[0]
        == (clean_converted_term_sheet(source)[0])
    )


def test_comment_like_text_in_inline_code_is_not_a_comment() -> None:
    source = "# 실제 제목\n\n설명 `<!--` 표기\n\n## 1. 개요\n\n본문\n"
    front, body, _ = split_result(source)
    assert front["title"] == "실제 제목"
    assert "설명 `<!--` 표기\n\n## 1. 개요\n\n본문" in body

    outline = "[포맷: DOCX | 작성자: 팀]\n문서 구조:\n- 1. 개요\n\n## 1. 개요\n\n`<!--` 기호\n"
    _, body, notes = split_result(outline)
    assert "문서 구조" not in body
    assert any("removed verified converter outline" in note for note in notes)


@pytest.mark.parametrize(
    "source",
    [
        "# 가상 표지\n\n## 2027-03-15\n\n![현장 지도](map.png)\n\n## 결정 사항\n",
        "# Term Sheet\n\n가상 부제\n\n## 2027-03-15\n\n![현장 지도](map.png)\n\n## 결정 사항\n",
    ],
)
def test_a_date_heading_is_a_chapter_unless_a_term_sheet_line_is_right_before_it(
    source: str,
) -> None:
    front, body, notes = split_result(source)
    assert "date" not in front
    assert "## 2027-03-15\n\n![현장 지도](map.png)" in body
    assert not any("map.png" in note for note in notes)


@pytest.mark.parametrize(
    ("item", "heading", "removed"),
    [
        ("Loan", "## Loan#", False),
        ("Loan#", "## Loan#", True),
        ("Loan", "## Loan ##", False),
        ("Loan ##", "## Loan ##", True),
    ],
)
def test_an_outline_item_must_be_the_heading_text_the_engine_shows(
    item: str, heading: str, removed: bool
) -> None:
    shown = MarkdownParser.H2_PATTERN.match(heading)
    assert shown is not None and (shown.group(1).strip() == item) is removed
    source = f"[포맷: DOCX | 작성자: Team]\n문서 구조:\n- {item}\n\n{heading}\n"
    _, body, notes = split_result(source)
    assert ("문서 구조" not in body) is removed
    assert heading in body
    if not removed:
        assert any("kept converter outline" in note for note in notes)


def test_a_moved_title_is_the_heading_text_the_engine_shows() -> None:
    front, _, _ = split_result("# 가상 제목 #\n\n## 1. 개요\n")
    assert front["title"] == "가상 제목 #"


@pytest.mark.parametrize(
    "line",
    ["1. Action item", "1. Strictly Confidential"],
)
def test_a_numbered_cover_line_is_never_moved_and_is_reported_once(line: str) -> None:
    source = f"{line}\n\nTerm Sheet\n\n2027-03-15\n\n## Decisions\n"
    front, body, notes = split_result(source)
    assert "title" not in front and "confidential_label" not in front
    assert line in body
    assert len([note for note in notes if note.startswith("line 1:")]) == 1


@pytest.mark.parametrize("images", ["![A](a.png) ![B](b.png)", "![A]()", "![A](<>)"])
def test_a_numbered_line_is_a_chapter_only_before_one_image_with_a_destination(
    images: str,
) -> None:
    _, body, notes = split_result(f"## 본문\n\n1. 항목\n\n{images}\n")
    assert "## 1. 항목" not in body and "\n1. 항목\n" in body
    assert any('kept numbered line "1. 항목"' in note for note in notes)


def test_a_run_of_converter_banners_is_one_preamble_and_cleanup_is_idempotent() -> None:
    source = "[포맷: DOCX | 작성자: A]\n\n[포맷: HWP | 작성자: B]\n\n## 1. 개요\n"
    once, report = clean_converted_term_sheet(source)
    assert "포맷:" not in once
    assert [note for note in report.lines() if "banner" in note] == [
        "line 1: removed external converter metadata banner",
        "line 3: removed external converter metadata banner",
    ]
    assert clean_converted_term_sheet(once)[0] == once


# ── Lines an HTML comment touches (2026-12-09) ─────────────────────────────
# The 60a0b3e port kept every comment-touched block unread, so a chapter
# heading with a trailing comment ended no cover and the DOCX had no title.

FRONT = "---\nprepared_by: 가상 기관\ndisclaimer: 시험용 가상 예시입니다.\n---\n\n"
AMOUNTS = "| 구분 | 내용 |\n|---|---|\n| 금액 | 100억원 |\n"


def clean_and_render(source: str) -> tuple[str, list[str], DocxDocument]:
    """Clean, then convert strictly as `md-to-word --strict` does; reopen the DOCX."""
    cleaned, report = clean_converted_term_sheet(source)
    model = MarkdownParser().parse(cleaned)
    doc = IBDocumentRenderer(options=RenderOptions(strict=True)).render(model)
    buffer = BytesIO()
    doc.save(buffer)
    return cleaned, report.lines(), Document(BytesIO(buffer.getvalue()))


@pytest.mark.parametrize(
    ("chapter", "heading"),
    [
        ("## Key Terms <!-- 변환기 메모 -->", "Key Terms"),  # reviewer's case (A)
        ("## Key Terms <!-- 변환기 메모\n이어지는 메모 -->", "Key Terms"),  # runs on (C)
        ("<!-- 변환기 메모 --> ## Key Terms", "Key Terms"),  # before the marker (E)
        ("1. 개요 <!-- 변환기 메모 -->", "1. 개요"),  # numbered line before a table (F)
        # Second PR feedback: up to three spaces in, as a heading without a comment
        ("  ## Key Terms <!-- 변환기 메모 -->", "Key Terms"),
        (" ## Key Terms <!-- 변환기 메모\n이어지는 메모 -->", "Key Terms"),
        ("   <!-- 변환기 메모 --> ## Key Terms", "Key Terms"),
    ],
)
def test_a_chapter_line_with_a_comment_ends_the_cover_and_converts(
    chapter: str, heading: str
) -> None:
    source = f"{FRONT}# 가상 발행 조건\n\n{chapter}\n\n{AMOUNTS}"
    cleaned, notes, doc = clean_and_render(source)
    assert "title: 가상 발행 조건" in cleaned
    comment = chapter[chapter.index("<!--") : chapter.index("-->") + 3]
    assert comment in cleaned  # kept where it was
    shown = [(p.text, getattr(p.style, "name", None)) for p in doc.paragraphs]
    assert ("가상 발행 조건", "Title") in shown
    assert (heading, "Heading 2") in shown
    assert not any("메모" in text or "<!--" in text for text, _ in shown)
    assert not any("no chapter heading found" in note for note in notes)
    assert clean_converted_term_sheet(cleaned)[0] == cleaned


@pytest.mark.parametrize("indent", [" ", "  ", "   "])
@pytest.mark.parametrize(
    ("before", "after"),
    [
        ("", " <!-- 변환기 메모 -->"),
        ("<!-- 변환기 메모 --> ", ""),
        ("", " <!-- 변환기 메모\n이어지는 메모 -->"),
    ],
)
@pytest.mark.parametrize(
    "body",
    [
        "# 가상 발행 조건\n\n{i}{b}## Key Terms{a}\n\n본문\n",
        "# 가상 발행 조건\n\n{i}{b}1. 개요{a}\n\n" + AMOUNTS,
        "# 가상 발행 조건\n\n{i}{b}**1. 개요**{a}\n\n본문\n",
        "{i}{b}# 가상 발행 조건{a}\n\n## 1. 개요\n\n본문\n",
    ],
)
def test_an_indented_line_reads_the_same_with_or_without_a_comment(
    body: str, before: str, after: str, indent: str
) -> None:
    # A heading is read up to three spaces in; numbered and cover lines only
    # at column 0. A comment changes neither: the result is the plain one's.
    commented, _ = clean_converted_term_sheet(body.format(i=indent, b=before, a=after))
    plain, _ = clean_converted_term_sheet(body.format(i=indent, b="", a=""))
    assert commented.replace(before, "", 1).replace(after, "", 1) == plain


@pytest.mark.parametrize(
    "chapter",
    ["## Key Terms", "## Key Terms <!-- 변환기 메모 -->", "<!-- 변환기 메모 --> ## Key Terms"],
)
def test_four_spaces_in_a_chapter_line_is_an_indented_block_with_or_without_a_comment(
    chapter: str,
) -> None:
    source = f"# 가상 발행 조건\n\n    {chapter}\n\n본문\n"
    cleaned, report = clean_converted_term_sheet(source)
    assert cleaned == f"---\nprofile: term-sheet\n---\n\n{source}"  # nothing moved
    assert "no chapter heading found: cover lines were not moved" in report.lines()


def test_a_numbered_chapter_keeps_its_comment_after_the_heading_marker() -> None:
    cleaned, notes, _ = clean_and_render(
        f"{FRONT}# 가상 발행 조건\n\n**1. 개요** <!-- 변환기 메모 -->\n\n본문\n"
    )
    assert "\n## 1. 개요 <!-- 변환기 메모 -->\n" in cleaned
    assert any(
        'heading "**1. 개요** <!-- 변환기 메모 -->" -> "## 1. 개요 <!-- 변환기 메모 -->"' in note
        for note in notes
    )


def test_a_cover_title_moves_without_its_comment_which_stays_in_place() -> None:
    source = f"{FRONT}# 가상 발행 조건 <!-- 변환기 메모 -->\n\n## 1. 개요\n\n{AMOUNTS}"
    cleaned, notes, doc = clean_and_render(source)
    front = yaml.safe_load(cleaned.split("---\n", 2)[1])
    assert front["title"] == "가상 발행 조건"
    assert "\n<!-- 변환기 메모 -->\n\n## 1. 개요\n" in cleaned
    assert "line 6: kept the HTML comment of that line: " + '"<!-- 변환기 메모 -->"' in notes
    shown = [p.text for p in doc.paragraphs]
    assert "가상 발행 조건" in shown and not any("<!--" in text for text in shown)
    assert clean_converted_term_sheet(cleaned)[0] == cleaned


def test_removed_cover_lines_leave_their_comments_in_place() -> None:
    source = (
        "Strictly Confidential <!-- 표지 메모 -->\n\n# 가상 발행 조건\n\n"
        "![image](logo.png) <!-- 로고 -->\n\nStrictly Confidential\n\n## 1. 개요\n"
    )
    front, body, notes = split_result(source)
    assert front["confidential_label"] == "Strictly Confidential"
    assert body == "\n<!-- 표지 메모 -->\n\n<!-- 로고 -->\n\n## 1. 개요\n"
    assert [note for note in notes if note.startswith("line 5:")] == [
        'line 5: removed cover image "logo.png": set it as the house style.logo if it is the logo',
        'line 5: kept the HTML comment of that line: "<!-- 로고 -->"',
    ]
    assert 'line 1: kept the HTML comment of that line: "<!-- 표지 메모 -->"' in notes


@pytest.mark.parametrize(
    "line",
    [
        "# 가상 <!-- 숨은 제목 --> 발행 조건",
        "<!-- 숨은 제목 -->**가상 발행 조건**",
    ],
)
def test_hidden_text_never_reaches_the_frontmatter(line: str) -> None:
    front, body, _ = split_result(f"{line}\n\n## 1. 개요\n")
    assert "숨은 제목" not in str(front) and "<!-- 숨은 제목 -->" in body
    assert front["title"].split() == ["가상", "발행", "조건"]


def test_a_comment_inside_a_numbered_line_keeps_the_line_and_is_reported() -> None:
    line = "1. 개<!-- 숨은 메모 -->요"
    _, body, notes = split_result(f"## 본문\n\n{line}\n\n{AMOUNTS}")
    assert f"\n{line}\n" in body and "## 1. 개" not in body
    assert any("an HTML comment lies inside its text" in note for note in notes)


@pytest.mark.parametrize(
    ("lines", "shown"),
    [
        ("Strictly Confidential\n<!-- 메모 --> 추가 문장", "Strictly Confidential 추가 문장"),
        ("<!-- 메모 --> Strictly Confidential\n추가 문장", "Strictly Confidential 추가 문장"),
    ],
)
def test_a_paragraph_runs_on_through_a_comment_as_the_parser_reads_it(
    lines: str, shown: str
) -> None:
    model = MarkdownParser(profile="plain").parse(f"# T\n\n{lines}\n")
    assert [getattr(element.content, "text", None) for element in model.elements[1:]] == [shown]
    front, body, notes = split_result(f"{lines}\n\n## 1. 개요\n")
    assert "confidential_label" not in front
    assert lines in body
    assert any("kept a HTML comment block before the first chapter" in note for note in notes)


def test_the_cleanup_reads_the_text_the_parser_shows() -> None:
    from converted_md_cleaner import _split_blocks

    lines = [
        "# 표지 <!-- 메모 -->",
        "",
        "본문 <!-- 여러 줄",
        "# 숨은 제목",
        "--> 이어짐",
        "다음 줄",
        "<!-- 한 줄 -->",
        "`<!--` 코드",
        "",
    ]
    blocks, trailing = _split_blocks(lines)
    shown = [""] * len(lines)
    for block in blocks:
        shown[block.start : block.start + len(block.lines)] = block.shown
    assert shown == MarkdownParser._strip_comments(lines)
    assert [block.kind for block in blocks] == ["comment", "comment", "comment", "text"]
    assert trailing == [""]
