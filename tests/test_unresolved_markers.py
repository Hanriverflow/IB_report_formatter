"""Unresolved markers left in the rendered text (hangeul-gosu review H1).

The runner lists every `[확인 필요: …]`, `[… 확인]` and `○○` a reader sees in
the rendered document (`content_checks.unresolved_markers`), as Word shows it:
escaped and emphasised markers count as they read (owner decision,
2026-12-09), code does not. The list never changes `ok` or the document.
Each seeded marker is asserted on its own, never as a count alone.
"""

import json
import time
from pathlib import Path

import pytest
from docx import Document
from docx.document import Document as DocxDocument
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from content_checks import _CODE_BLOCK_BOOKMARK_PREFIX, unresolved_markers
from document_model import ElementType
from docx_audit import inspect_document
from ib_renderer import IBDocumentRenderer
from md_parser import parse_markdown_file
from scripts import agent_render
from scripts.agent_render import render_document
from scripts.sample_corpus import PROJECT_ROOT, sample_cases

FENCE = "```"

# The reproduction of the review (§H1): it passed with `ok: true` and nothing reported.
REVIEW = """---
profile: plain
---
학생 읽기 태도 조사에서 ○○ 영역의 요구도가 높았다. [발행처 확인]

조건 하나는 [확인 필요: 상환 순위]로 남아 있다.
"""


def render(tmp_path: Path, text: str, profile: str | None = None) -> dict:
    source = tmp_path / "draft.md"
    source.write_text(text, encoding="utf-8")
    return render_document(str(source), str(tmp_path / "render-01"), profile)


def listed(result: dict) -> list[tuple[str, str, str | None]]:
    return [
        (item["marker"], item["part"], item["heading"]) for item in result["unresolved_markers"]
    ]


def body_document(*paragraphs: str) -> DocxDocument:
    """A document whose main body holds the given paragraph contents as XML."""
    doc = Document()
    body = doc.element.body
    for content in paragraphs:
        body.insert(len(body) - 1, parse_xml(f"<w:p {nsdecls('w')}>{content}</w:p>"))
    return doc


def text_run(text: str, properties: str = "") -> str:
    return f'<w:r>{properties}<w:t xml:space="preserve">{text}</w:t></w:r>'


def markers(doc: DocxDocument) -> list[str]:
    return [item["marker"] for item in unresolved_markers(doc)]


# ═══════════════════════════════════════════════════════════════════════════════
# THE RUNNER
# ═══════════════════════════════════════════════════════════════════════════════


def test_the_review_reproduction_lists_each_marker_and_stays_ok(tmp_path: Path) -> None:
    result = render(tmp_path, REVIEW)
    assert result["ok"] and result["status"] == "ready_for_review"
    assert result["diagnostics"] == [] and result["render_warnings"] == []
    first, second, third = result["unresolved_markers"]
    assert first == {
        "marker": "○○",
        "part": "body",
        "heading": None,
        "context": "학생 읽기 태도 조사에서 ○○ 영역의 요구도가 높았다. [발행처 확인]",
    }
    assert second == {
        "marker": "[발행처 확인]",
        "part": "body",
        "heading": None,
        "context": "…생 읽기 태도 조사에서 ○○ 영역의 요구도가 높았다. [발행처 확인]",
    }
    assert third == {
        "marker": "[확인 필요: 상환 순위]",
        "part": "body",
        "heading": None,
        "context": "조건 하나는 [확인 필요: 상환 순위]로 남아 있다.",
    }
    # docx-audit's own report stays unchanged: content checks go in the runner's
    # result only (owner decision HD3).
    assert result["audit"]["warnings"] == []
    assert not {"unresolved_markers", "office_notation", "abbreviation_reuse"} & set(
        result["audit"]
    )


def test_the_cli_prints_the_list(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    source = tmp_path / "draft.md"
    source.write_text(REVIEW, encoding="utf-8")
    code = agent_render.main([str(source), "--output-dir", str(tmp_path / "render-01")])
    printed = json.loads(capsys.readouterr().out)
    assert code == 0
    assert [item["marker"] for item in printed["unresolved_markers"]] == [
        "○○",
        "[발행처 확인]",
        "[확인 필요: 상환 순위]",
    ]
    saved = json.loads((tmp_path / "render-01" / "result.json").read_text(encoding="utf-8"))
    assert saved["unresolved_markers"] == printed["unresolved_markers"]


def test_a_document_without_markers_lists_none(tmp_path: Path) -> None:
    result = render(
        tmp_path, "---\nprofile: plain\n---\n확인 결과를 적는다. [붙임 1] 확인서 [확인서]\n"
    )
    assert result["ok"] and result["unresolved_markers"] == []


def test_a_rejected_document_lists_no_markers(tmp_path: Path) -> None:
    result = render(tmp_path, "---\nprofile: plain\n---\n[확인 필요: 금리] @tbl-missing 참조\n")
    assert not result["ok"] and result["output"]["path"] is None
    assert result["unresolved_markers"] == []


# ═══════════════════════════════════════════════════════════════════════════════
# WHAT IS READ
# ═══════════════════════════════════════════════════════════════════════════════


def test_code_is_not_read(tmp_path: Path) -> None:
    text = (
        "---\nprofile: plain\n---\n"
        "인라인 `[확인 필요: 인라인 코드]` 표기.\n\n"
        f"{FENCE}text\n[확인 필요: 코드 블록]\n○○\n{FENCE}\n\n"
        f"{FENCE}chart\ntype: bar\ntitle: '[확인 필요: 꺼진 차트]'\n{FENCE}\n\n"
        "~~~\n[물결 울타리 확인]\n~~~\n"
    )
    result = render(tmp_path, text)
    assert result["ok"] and result["unresolved_markers"] == []
    document = Document(result["output"]["path"])
    panels = [
        name
        for name in document.element.body.xpath(".//w:bookmarkStart/@w:name")
        if name.startswith(_CODE_BLOCK_BOOKMARK_PREFIX)
    ]
    assert len(panels) == 3


def test_escaped_and_emphasised_markers_are_listed_as_they_read(tmp_path: Path) -> None:
    text = (
        "---\nprofile: plain\n---\n"
        "이스케이프 \\[확인 필요: 금리\\].\n\n"
        "굵게 [확인 필요: **상환 순위**] 와 *[담보 확인]*.\n\n"
        "코드를 품은 [확인 필요: `조건`] 표시.\n"
    )
    result = render(tmp_path, text)
    assert result["ok"]
    assert listed(result) == [
        ("[확인 필요: 금리]", "body", None),
        ("[확인 필요: 상환 순위]", "body", None),
        ("[담보 확인]", "body", None),
        ("[확인 필요: 조건]", "body", None),
    ]


def test_markers_are_listed_wherever_a_reader_sees_them(tmp_path: Path) -> None:
    text = """---
title: "가상 보고서 [확인 필요: 제목]"
company: "가나다증권 [확인 필요: 회사명]"
toc: true
terms:
  rate: "[확인 필요: 금리]"
---

# 개요 [목차 확인]

금리는 {{rate}}이다.

| 구분 | 내용 |
|---|---|
| 담보 | [확인 필요: 표 칸] |

- 목록 ○○○

> **참고**: 콜아웃 [확인 필요: 콜아웃]

각주 문장[^1].

[^1]: 각주 [확인 필요: 각주].
"""
    result = render(tmp_path, text, "ib-report")
    assert result["ok"]
    company, title, company_again, *rest = listed(result)
    # The cover shows the company, the title and the company again before any heading.
    assert title == ("[확인 필요: 제목]", "body", None)
    assert company == company_again == ("[확인 필요: 회사명]", "body", None)
    heading = "개요 [목차 확인]"
    assert rest == [
        # The heading is listed once: the table of contents repeats it, unread.
        ("[목차 확인]", "body", heading),
        ("[확인 필요: 금리]", "body", heading),
        ("[확인 필요: 표 칸]", "body", heading),
        ("○○○", "body", heading),
        ("[확인 필요: 콜아웃]", "body", heading),
        # The disclaimer page names the company under its own heading.
        ("[확인 필요: 회사명]", "body", "면책 조항"),
        ("[확인 필요: 각주]", "footnotes", None),
        ("[확인 필요: 회사명]", "header", None),
    ]


def test_link_text_is_read_and_its_address_is_not(tmp_path: Path) -> None:
    text = (
        "---\nprofile: plain\n---\n"
        "[\\[확인 필요: 주소\\]](https://example.com/a) 와 [안내](https://example.com/○○).\n"
    )
    result = render(tmp_path, text)
    assert result["ok"] and listed(result) == [("[확인 필요: 주소]", "body", None)]


def test_a_theme_code_font_is_read_from_the_code_panel(tmp_path: Path) -> None:
    theme = tmp_path / "theme.yaml"
    theme.write_text("CODE_FONT: Courier New\n", encoding="utf-8")
    text = (
        f"---\nprofile: plain\ntheme: {theme.as_posix()}\n---\n"
        "인라인 `[확인 필요: 인라인 코드]` 표기.\n\n"
        f"{FENCE}\n[확인 필요: 코드 블록]\n{FENCE}\n"
    )
    result = render(tmp_path, text)
    assert result["ok"] and result["unresolved_markers"] == []


def test_code_in_the_body_font_reads_as_text(tmp_path: Path) -> None:
    # Where text is set in the code font, inline code looks like text and is read.
    theme = tmp_path / "theme.yaml"
    theme.write_text("body_font: Consolas\n", encoding="utf-8")
    text = (
        f"---\nprofile: plain\ntheme: {theme.as_posix()}\n---\n"
        "본문 [확인 필요: 본문] 과 인라인 `[확인 필요: 인라인 코드]`.\n\n"
        f"{FENCE}\n[확인 필요: 코드 블록]\n{FENCE}\n"
    )
    result = render(tmp_path, text)
    assert result["ok"]
    assert [item["marker"] for item in result["unresolved_markers"]] == [
        "[확인 필요: 본문]",
        "[확인 필요: 인라인 코드]",
    ]


def test_the_code_panel_mark_is_the_renderers() -> None:
    expected = IBDocumentRenderer._SEMANTIC_BOOKMARK_PREFIX + ElementType.CODE_BLOCK.name + "_"
    assert _CODE_BLOCK_BOOKMARK_PREFIX == expected


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("[확인 필요]", ["[확인 필요]"]),
        ("[확인필요: 금리]", ["[확인필요: 금리]"]),
        ("[금리 확인 필요]", ["[금리 확인 필요]"]),
        ("[확인]", ["[확인]"]),
        ("[미확인]", ["[미확인]"]),
        ("○ 하나와 ○ 하나", []),
        ("[확인서] [확인 요청서] 확인 필요", []),
        ("[금리] 확인", []),
    ],
)
def test_marker_forms(text: str, expected: list[str]) -> None:
    assert markers(body_document(text_run(text))) == expected


# ═══════════════════════════════════════════════════════════════════════════════
# WORD CONTENT THAT IS NOT SHOWN
# ═══════════════════════════════════════════════════════════════════════════════


def test_field_instructions_are_not_read_and_results_are() -> None:
    doc = body_document(
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> DOCPROPERTY "[속성 확인]" </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        + text_run("[결과 확인]")
        + '<w:r><w:fldChar w:fldCharType="end"/></w:r>',
        '<w:fldSimple w:instr=" AUTHOR [작성자 확인] ">'
        + text_run("[단순 필드 확인]")
        + "</w:fldSimple>",
    )
    assert markers(doc) == ["[결과 확인]", "[단순 필드 확인]"]


def test_a_footnote_referenced_again_reads_as_a_note_mark(tmp_path: Path) -> None:
    # The later reference is a NOTEREF field; its number reads as the note
    # mark (U+FFFC), like the first reference, and the context drops it.
    body = (
        "---\nprofile: plain\n---\n"
        "지원금[^1]은 확정되었다. 기준일[^1] [확인 필요: 기준일[^1]] 금리 ○○%[^1]\n\n"
        "[^1]: 가상의 조건이다.\n"
    )
    result = render(tmp_path, body)
    assert result["ok"], result["diagnostics"]
    found = [(item["marker"], item["context"]) for item in result["unresolved_markers"]]
    assert found == [
        ("[확인 필요: 기준일￼]", "지원금은 확정되었다. 기준일 [확인 필요: 기준일] 금리 ○○%"),
        ("○○", "… 확정되었다. 기준일 [확인 필요: 기준일] 금리 ○○%"),
    ]


def test_a_table_of_contents_is_not_read() -> None:
    doc = body_document(
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve">TOC \\o "1-4"</w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>',
        text_run("[목차 확인]"),
        text_run("마지막 항목 [목차 끝 확인]") + '<w:r><w:fldChar w:fldCharType="end"/></w:r>',
        '<w:fldSimple w:instr="TOC \\o">' + text_run("[단순 목차 확인]") + "</w:fldSimple>",
        text_run("[본문 확인]"),
    )
    assert markers(doc) == ["[본문 확인]"]


def test_hidden_deleted_and_moved_away_text_is_not_read() -> None:
    doc = body_document(
        text_run("[숨김 확인]", "<w:rPr><w:vanish/></w:rPr>"),
        text_run("[숨김 해제 확인]", '<w:rPr><w:vanish w:val="0"/></w:rPr>'),
        '<w:del w:id="1" w:author="가상"><w:r><w:delText>[삭제 확인]</w:delText></w:r></w:del>',
        '<w:moveFrom w:id="2" w:author="가상">' + text_run("[이동 확인]") + "</w:moveFrom>",
        '<w:ins w:id="3" w:author="가상">' + text_run("[삽입 확인]") + "</w:ins>",
    )
    assert markers(doc) == ["[숨김 해제 확인]", "[삽입 확인]"]


def test_only_the_read_branch_of_alternate_content_is_read() -> None:
    mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    doc = body_document(
        f'<mc:AlternateContent xmlns:mc="{mc}">'
        f'<mc:Choice Requires="w14">{text_run("[선택 확인]")}</mc:Choice>'
        f"<mc:Fallback>{text_run('[대체 확인]')}</mc:Fallback>"
        "</mc:AlternateContent>"
    )
    assert markers(doc) == ["[선택 확인]"]


def test_headers_and_footers_are_listed_once_for_the_same_text() -> None:
    doc = body_document(text_run("[본문 확인]"))
    doc.sections[0].header.paragraphs[0].text = "가나다 [확인 필요: 회사명]"
    doc.sections[0].footer.paragraphs[0].text = "쪽 [쪽 표시 확인]"
    doc.add_section()
    doc.sections[1].header.is_linked_to_previous = False
    doc.sections[1].header.paragraphs[0].text = "가나다 [확인 필요: 회사명]"
    doc.sections[1].footer.is_linked_to_previous = False
    doc.sections[1].footer.paragraphs[0].text = "다른 쪽 [쪽 표시 확인]"
    assert [(item["marker"], item["part"]) for item in unresolved_markers(doc)] == [
        ("[본문 확인]", "body"),
        ("[확인 필요: 회사명]", "header"),
        ("[쪽 표시 확인]", "footer"),
        ("[쪽 표시 확인]", "footer"),
    ]


def test_a_header_of_many_markers_is_read_in_linear_time() -> None:
    # Each header marker was compared with every marker listed so far: 32,000
    # different markers in a header took 31 seconds.
    count = 40000
    text = " ".join(f"○○ {index}" for index in range(count))
    doc = body_document(text_run("[본문 확인]"))
    doc.sections[0].header.paragraphs[0].text = text
    doc.add_section()
    doc.sections[1].header.is_linked_to_previous = False
    doc.sections[1].header.paragraphs[0].text = text
    started = time.perf_counter()
    found = unresolved_markers(doc)
    assert time.perf_counter() - started < 10
    # The second section repeats the first one's header: listed once.
    assert [item["part"] for item in found] == ["body"] + ["header"] * count
    assert found[1]["context"] == "○○ 0 ○○ 1 ○○ 2 ○○ 3 ○○ 4 ○○ 5 ○○…"
    assert found[-1]["marker"] == "○○"
    assert found[-1]["context"] == "…95 ○○ 39996 ○○ 39997 ○○ 39998 ○○ 39999"


def test_reading_changes_nothing(tmp_path: Path) -> None:
    result = render(tmp_path, REVIEW)
    path = Path(result["output"]["path"])
    before = path.read_bytes()
    document = Document(str(path))
    xml = document.element.xml
    assert len(unresolved_markers(document)) == 3
    assert document.element.xml == xml and path.read_bytes() == before
    assert inspect_document(document).warnings == []


# ═══════════════════════════════════════════════════════════════════════════════
# REPOSITORY SAMPLES
# ═══════════════════════════════════════════════════════════════════════════════


@pytest.mark.parametrize(
    "case",
    sample_cases(),
    ids=lambda case: case.output_relative.with_suffix("").as_posix().replace("/", "--"),
)
def test_repository_samples_hold_no_unresolved_marker(case) -> None:
    model = parse_markdown_file(
        str(PROJECT_ROOT / case.source),
        profile=case.options.profile,
        asset_roots=case.options.asset_roots,
    )
    doc = IBDocumentRenderer(options=case.options).render(model)
    assert unresolved_markers(doc) == []
