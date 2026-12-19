"""Changes between two renders and locked wording (hangeul-gosu H6); fictional data only.

`--previous-docx` lists where the shown text of a new render differs from an
earlier one, so a request to revise one part can be checked against what else
moved. `--locked-text` lists the paragraphs of a text file the new document
does not show. Both read the saved DOCX as Word shows it, are listed only in
the runner's result and never change `ok` or the document. Every document
here is parsed and rendered by the real runner.
"""

import io
import json
import sys
import time
import types
from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document
from hypothesis import given, settings
from hypothesis import strategies as st

import content_checks
from content_checks import _differences, _differing_middle, locked_text, text_changes
from scripts.agent_render import main, render_document

FRONT = "---\nprofile: business-report\ntitle: 가상 대출 조건 검토\n---\n\n"
FIRST = (
    "# 1. 개요\n\n"
    "가나다물산 주식회사는 라마바은행에서 운전자금 100억원을 빌린다.\n\n"
    "본 문서의 조건은 가상이며 확정된 것이 아니다.\n\n"
    "# 2. 조건\n\n"
    "| 구분 | 내용 |\n|---|---|\n| 금리 | 연 4.50% |\n| 만기 | 2028. 10. 15. |\n\n"
    "상환은 만기에 한 번에 한다.[^1]\n\n"
    "[^1]: 조기 상환 수수료는 없다.\n"
)
# Four seeded edits: an amount, a table cell, a new chapter and a footnote.
SECOND = (
    FIRST.replace("100억원", "120억원")
    .replace("연 4.50%", "연 4.75%")
    .replace("수수료는 없다", "수수료는 1%이다")
    .replace("\n[^1]:", "\n# 3. 담보\n\n담보는 없다.\n\n[^1]:")
)
SEEDED_CHANGES = [
    {
        "kind": "changed",
        "part": "body",
        "heading": "1. 개요",
        "before": ["가나다물산 주식회사는 라마바은행에서 운전자금 100억원을 빌린다."],
        "after": ["가나다물산 주식회사는 라마바은행에서 운전자금 120억원을 빌린다."],
        "changed_from": "0",
        "changed_to": "2",
    },
    {
        "kind": "changed",
        "part": "body",
        "heading": "2. 조건",
        "before": ["연 4.50%"],
        "after": ["연 4.75%"],
        "changed_from": "50",
        "changed_to": "75",
    },
    {
        "kind": "added",
        "part": "body",
        "heading": "3. 담보",
        "before": [],
        "after": ["3. 담보", "담보는 없다."],
    },
    {
        "kind": "changed",
        "part": "footnotes",
        "heading": None,
        "before": ["조기 상환 수수료는 없다."],
        "after": ["조기 상환 수수료는 1%이다."],
        "changed_from": "없",
        "changed_to": "1%이",
    },
]


def run(tmp_path: Path, name: str, body: str, front: str = FRONT, **options) -> dict:
    tmp_path.mkdir(parents=True, exist_ok=True)
    source = tmp_path / f"{name}.md"
    source.write_text(front + body, encoding="utf-8")
    return render_document(str(source), str(tmp_path / f"render-{name}"), **options)


def changes(tmp_path: Path, first: str, second: str, front: str = FRONT, front2: str | None = None):
    """The `text_changes` entry of `second` rendered against the render of `first`."""
    earlier = run(tmp_path, "v1", first, front)
    assert earlier["ok"], earlier["diagnostics"]
    later = run(tmp_path, "v2", second, front2 or front, previous_docx=earlier["output"]["path"])
    assert later["ok"], later["diagnostics"]
    assert later["content_check_errors"] == []
    assert later["text_changes"]["status"] == "compared"
    return later["text_changes"]["changes"]


def locked(tmp_path: Path, body: str, wording: str, front: str = FRONT) -> dict:
    tmp_path.mkdir(parents=True, exist_ok=True)
    (tmp_path / "locked.txt").write_text(wording, encoding="utf-8")
    result = run(tmp_path, "doc", body, front, locked_text=str(tmp_path / "locked.txt"))
    assert result["ok"], result["diagnostics"]
    assert result["content_check_errors"] == []
    assert result["locked_text"]["status"] == "checked"
    return result["locked_text"]


# ═══════════════════════════════════════════════════════════════════════════════
# CHANGES BETWEEN TWO RENDERS
# ═══════════════════════════════════════════════════════════════════════════════


def test_every_seeded_edit_is_listed_and_nothing_else(tmp_path: Path) -> None:
    found = changes(tmp_path, FIRST, SECOND)
    for seeded in SEEDED_CHANGES:
        assert seeded in found
    assert found == SEEDED_CHANGES


def test_the_entry_names_the_earlier_file(tmp_path: Path) -> None:
    earlier = run(tmp_path, "v1", FIRST)
    later = run(tmp_path, "v2", SECOND, previous_docx=earlier["output"]["path"])
    entry = later["text_changes"]
    assert entry["path"] == earlier["output"]["path"]
    assert entry["sha256"] == earlier["output"]["sha256"]


def test_the_same_text_lists_nothing(tmp_path: Path) -> None:
    assert changes(tmp_path, FIRST, FIRST) == []


def test_formatting_alone_is_not_a_change(tmp_path: Path) -> None:
    bold = FIRST.replace("운전자금 100억원", "**운전자금 100억원**").replace(
        "상환은 만기에", "*상환은* 만기에"
    )
    assert changes(tmp_path, FIRST, bold) == []


def test_spacing_inside_a_paragraph_is_a_change(tmp_path: Path) -> None:
    (change,) = changes(tmp_path, FIRST, FIRST.replace("한 번에 한다", "한번에 한다"))
    assert change["kind"] == "changed" and change["heading"] == "2. 조건"
    assert (change["changed_from"], change["changed_to"]) == (" ", "")


def test_a_removed_paragraph_is_listed_under_its_earlier_heading(tmp_path: Path) -> None:
    removed = FIRST.replace("본 문서의 조건은 가상이며 확정된 것이 아니다.\n\n", "")
    assert changes(tmp_path, FIRST, removed) == [
        {
            "kind": "removed",
            "part": "body",
            "heading": "1. 개요",
            "before": ["본 문서의 조건은 가상이며 확정된 것이 아니다."],
            "after": [],
        }
    ]


def test_a_moved_paragraph_is_removed_in_one_place_and_added_in_the_other(tmp_path: Path) -> None:
    line = "본 문서의 조건은 가상이며 확정된 것이 아니다.\n\n"
    moved = FIRST.replace(line, "").replace("상환은 만기에", line + "상환은 만기에")
    found = changes(tmp_path, FIRST, moved)
    assert [(change["kind"], change["heading"]) for change in found] == [
        ("removed", "1. 개요"),
        ("added", "2. 조건"),
    ]
    assert found[0]["before"] == found[1]["after"] == [line.strip()]


def test_several_paragraphs_rewritten_together_are_one_change(tmp_path: Path) -> None:
    rewritten = FIRST.replace(
        "가나다물산 주식회사는 라마바은행에서 운전자금 100억원을 빌린다.\n\n"
        "본 문서의 조건은 가상이며 확정된 것이 아니다.",
        "차주는 가나다물산 주식회사이다.\n\n대주는 라마바은행이다.\n\n금액은 100억원이다.",
    )
    (change,) = changes(tmp_path, FIRST, rewritten)
    assert change["kind"] == "changed" and len(change["before"]) == 2 and len(change["after"]) == 3
    assert "changed_from" not in change and "changed_to" not in change


def test_one_changed_cell_among_repeated_cells_is_one_change(tmp_path: Path) -> None:
    rows = "".join(f"| 항목 {index} | 해당 없음 | – |\n" for index in range(40))
    table = "# 표\n\n| 구분 | 내용 | 비고 |\n|---|---|---|\n" + rows
    edited = table.replace("| 항목 17 | 해당 없음 |", "| 항목 17 | 해당 있음 |")
    assert changes(tmp_path, table, edited) == [
        {
            "kind": "changed",
            "part": "body",
            "heading": "표",
            "before": ["해당 없음"],
            "after": ["해당 있음"],
            "changed_from": "없",
            "changed_to": "있",
        }
    ]


def test_a_header_change_is_listed_once(tmp_path: Path) -> None:
    front = "---\nprofile: business-report\ntitle: 가상 검토\ncompany: 가나다물산\n---\n\n"
    body = "# 1. 개요\n\n본문이다.\n\n## ---\n\n# 2. 다음\n\n다음 본문이다.\n"
    found = changes(tmp_path, body, body, front, front.replace("가나다물산", "라마바물산"))
    headers = [change for change in found if change["part"] == "header"]
    assert len(headers) == 1 and headers[0]["kind"] == "changed"
    assert "가나다물산" in headers[0]["before"][0] and "라마바물산" in headers[0]["after"][0]
    assert all(change["part"] in ("header", "footer") for change in found)


def test_code_is_compared_and_the_table_of_contents_is_not(tmp_path: Path) -> None:
    front = "---\nprofile: ib-report\ntitle: 가상 검토\ntoc: true\n---\n\n"
    body = "# 1. 개요\n\n본문이다.\n\n```\nrate = 4.50\n```\n"
    found = changes(
        tmp_path, body, body.replace("4.50", "4.75").replace("1. 개요", "1. 요약"), front
    )
    listed = [(change["before"], change["after"]) for change in found if change["part"] == "body"]
    assert (["rate = 4.50"], ["rate = 4.75"]) in listed
    # The heading is listed where it stands, not again as a contents entry.
    assert sum(before == ["1. 개요"] or "1. 개요" in before for before, _ in listed) == 1


# ═══════════════════════════════════════════════════════════════════════════════
# THE COMPARISON
# ═══════════════════════════════════════════════════════════════════════════════


def rebuilt(old: list[str], new: list[str]) -> list[str]:
    """`old` with every listed difference replaced by its later paragraphs."""
    result: list[str] = []
    place = 0
    for old_start, old_end, new_start, new_end in _differences(old, new):
        result.extend(old[place:old_start])
        result.extend(new[new_start:new_end])
        place = old_end
    return result + old[place:]


@settings(max_examples=400, deadline=None)
@given(
    st.lists(st.sampled_from("abcdefgh"), max_size=30),
    st.lists(st.sampled_from("abcdefgh"), max_size=30),
)
def test_the_differences_turn_the_earlier_list_into_the_later(
    old: list[str], new: list[str]
) -> None:
    found = _differences(old, new)
    assert rebuilt(old, new) == new
    place_old = place_new = 0
    for old_start, old_end, new_start, new_end in found:
        # In order, apart, never empty on both sides, and equal text between them.
        assert place_old <= old_start <= old_end and place_new <= new_start <= new_end
        assert old_end > old_start or new_end > new_start
        assert old[place_old:old_start] == new[place_new:new_start]
        place_old, place_new = old_end, new_end
    assert old[place_old:] == new[place_new:]


@settings(max_examples=200, deadline=None)
@given(st.lists(st.integers(0, 10_000), unique=True, max_size=40), st.data())
def test_single_edits_among_unique_paragraphs_are_found_exactly(numbers: list[int], data) -> None:
    old = [f"문단 {number}" for number in numbers]
    new = list(old)
    edits = sorted(data.draw(st.sets(st.integers(0, max(len(old) - 1, 0)), max_size=5)))
    edits = [index for index in edits if index < len(old)]
    for index in edits:
        new[index] = old[index] + " 고침"
    # Neighbouring edits are one stretch; each stretch holds only edited paragraphs.
    covered = [
        index
        for old_start, old_end, new_start, new_end in _differences(old, new)
        for index in range(old_start, old_end)
        if (old_end - old_start) == (new_end - new_start)
    ]
    assert covered == edits


def test_the_middle_two_texts_do_not_share() -> None:
    assert _differing_middle("연 4.50%", "연 4.75%") == ("50", "75")
    assert _differing_middle("가나다", "가나다") == ("", "")
    assert _differing_middle("가나", "가나나") == ("", "나")
    assert _differing_middle("aa", "aaa") == ("", "a")
    assert _differing_middle("", "새 글") == ("", "새 글")
    assert _differing_middle("앞 글", "뒤 말") == ("앞 글", "뒤 말")


def test_a_long_document_is_compared_in_near_linear_time() -> None:
    old = [f"문단 {index}" if index % 3 else "해당 없음" for index in range(300_000)]
    new = list(old)
    for index in range(1, 300_000, 1_000):
        new[index] = "고친 문단"
    del new[150_001:150_050]
    started = time.perf_counter()
    found = _differences(old, new)
    assert time.perf_counter() - started < 20
    assert rebuilt(old, new) == new and len(found) >= 299
    # No paragraph occurs once in both: one difference, found at once.
    started = time.perf_counter()
    assert _differences(["가"] * 200_000 + ["나"], ["다"] + ["가"] * 200_000) != []
    assert _differences(["가", "나"] * 100_000, ["나", "가"] * 100_000) != []
    assert time.perf_counter() - started < 20


# ═══════════════════════════════════════════════════════════════════════════════
# LOCKED WORDING
# ═══════════════════════════════════════════════════════════════════════════════

WORDING = (
    "본 문서의 조건은 가상이며   확정된 것이 아니다.\n"  # spaced differently
    "\n"
    "상환은 만기에 한 번에 한다.\n"  # followed by a note mark in the document
    "조기 상환 수수료는 없다.\n"  # a footnote
    "2028. 10. 15.\n"  # a table cell
    "라마바은행에서 운전자금 100억원을\n"  # part of a paragraph
)


def test_wording_the_document_shows_lists_nothing(tmp_path: Path) -> None:
    entry = locked(tmp_path, FIRST, WORDING)
    assert entry["findings"] == [] and entry["checked"] == 5
    assert entry["path"].endswith("locked.txt") and len(entry["sha256"]) == 64


def test_changed_wording_is_listed_with_the_nearest_paragraph(tmp_path: Path) -> None:
    entry = locked(tmp_path, SECOND, WORDING + "끝.\n")
    assert entry["checked"] == 5
    assert entry["findings"] == [
        {
            "kind": "missing",
            "line": 4,
            "text": "조기 상환 수수료는 없다.",
            "nearest": {"part": "footnotes", "heading": None, "text": "조기 상환 수수료는 1%이다."},
            "locked_part": "없",
            "shown_part": "1%이",
        },
        {
            "kind": "missing",
            "line": 6,
            "text": "라마바은행에서 운전자금 100억원을",
            "nearest": None,
        },
        {"kind": "too_short", "line": 7, "text": "끝."},
    ]


def test_wording_across_two_paragraphs_is_missing(tmp_path: Path) -> None:
    body = "# 장\n\n첫 문단의 끝이다.\n\n둘째 문단의 시작이다.\n"
    entry = locked(tmp_path, body, "첫 문단의 끝이다.둘째 문단의 시작이다.\n첫 문단의 끝이다.\n")
    assert [(finding["kind"], finding["line"]) for finding in entry["findings"]] == [("missing", 1)]


def test_wording_is_compared_as_shown(tmp_path: Path) -> None:
    body = "# 장\n\n가나다물산 주식회사는 **대주**에게 `ABC-1` 계좌로 갚는다.\n"
    entry = locked(
        tmp_path,
        body,
        "가나다물산 주식회사는 대주에게 ABC-1 계좌로 갚는다.\n"  # as shown: listed nothing
        "가나다물산 주식회사는 **대주**에게 `ABC-1` 계좌로 갚는다.\n"  # Markdown: not shown
        "가나다물산 주식회사는 대주에게 abc-1 계좌로 갚는다.\n",  # another case
    )
    assert [finding["line"] for finding in entry["findings"]] == [2, 3]
    assert (
        entry["findings"][0]["nearest"]["text"]
        == "가나다물산 주식회사는 대주에게 ABC-1 계좌로 갚는다."
    )


def test_a_byte_order_mark_and_blank_lines_are_not_wording(tmp_path: Path) -> None:
    entry = locked(tmp_path, FIRST, "﻿\n\n   \n상환은 만기에 한 번에 한다.\n\n")
    assert entry["findings"] == [] and entry["checked"] == 1


def test_house_text_and_headers_are_read(tmp_path: Path) -> None:
    front = "---\nprofile: business-report\ntitle: 가상 검토\ncompany: 가나다물산 주식회사\n---\n\n"
    entry = locked(tmp_path, "# 장\n\n본문이다.\n", "가나다물산 주식회사\n", front)
    assert entry["findings"] == [] and entry["checked"] == 1


def test_too_many_locked_paragraphs_are_an_error_of_the_check(tmp_path: Path) -> None:
    (tmp_path / "locked.txt").write_text("확정된 문단 하나이다.\n" * 2001, encoding="utf-8")
    result = run(tmp_path, "doc", FIRST, locked_text=str(tmp_path / "locked.txt"))
    assert result["ok"] is True
    assert result["locked_text"]["status"] == "failed" and result["locked_text"]["findings"] == []
    (error,) = result["content_check_errors"]
    assert (error["check"], error["code"]) == ("locked_text", "ValueError")
    assert "2,001 paragraphs" in error["message"]


def test_many_locked_paragraphs_are_checked_in_time() -> None:
    document = Document()
    for index in range(20_000):
        document.add_paragraph(f"가상 문단 {index}의 글이며 확정된 조건을 적는다.")
    present = [f"가상 문단 {index}의 글이며 확정된 조건을 적는다." for index in range(1_000)]
    absent = [f"가상 문단 {index}의 글이며 확정되지 않은 조건이다." for index in range(1_000)]
    started = time.perf_counter()
    found, checked = locked_text(document, "\n".join(present + absent))
    assert time.perf_counter() - started < 30
    assert checked == 2_000 and [finding["line"] for finding in found] == list(range(1_001, 2_001))
    assert all(finding["nearest"] is not None for finding in found)


# ═══════════════════════════════════════════════════════════════════════════════
# THE RUNNER
# ═══════════════════════════════════════════════════════════════════════════════


def test_without_the_options_nothing_is_compared(tmp_path: Path) -> None:
    result = run(tmp_path, "v1", FIRST)
    assert result["text_changes"] == {"status": "not_requested", "changes": []}
    assert result["locked_text"] == {"status": "not_requested", "checked": 0, "findings": []}


def test_the_lists_never_change_ok_or_the_document(tmp_path: Path) -> None:
    earlier = run(tmp_path, "v1", FIRST)
    (tmp_path / "locked.txt").write_text("이 문단은 문서에 없는 확정 문구이다.\n", encoding="utf-8")
    plain = run(tmp_path, "plain", SECOND)
    checked = run(
        tmp_path,
        "checked",
        SECOND,
        previous_docx=earlier["output"]["path"],
        locked_text=str(tmp_path / "locked.txt"),
    )
    assert checked["text_changes"]["changes"] and checked["locked_text"]["findings"]
    assert (
        (checked["ok"], checked["status"])
        == (plain["ok"], plain["status"])
        == (
            True,
            "ready_for_review",
        )
    )
    assert checked["diagnostics"] == plain["diagnostics"] == []

    def parts(path: str) -> dict[str, bytes]:
        with ZipFile(path) as package:
            return {
                name: package.read(name)
                for name in package.namelist()
                if name != "docProps/core.xml"
            }

    assert parts(checked["output"]["path"]) == parts(plain["output"]["path"])
    # The earlier document is read only.
    assert run(tmp_path, "again", FIRST)["output"]["sha256"] != ""
    with open(earlier["output"]["path"], "rb") as stream:
        import hashlib

        assert hashlib.sha256(stream.read()).hexdigest() == earlier["output"]["sha256"]


@pytest.mark.parametrize(
    ("option", "check", "content"),
    [
        ("previous_docx", "text_changes", None),  # no such file
        ("previous_docx", "text_changes", b"not a package"),
        ("locked_text", "locked_text", None),
        ("locked_text", "locked_text", "확정 문구".encode("utf-16")),
    ],
)
def test_a_file_that_cannot_be_read_fails_the_check_only(
    tmp_path: Path, option: str, check: str, content: bytes | None
) -> None:
    given_file = tmp_path / "given.bin"
    if content is not None:
        given_file.write_bytes(content)
    result = run(tmp_path, "doc", FIRST, **{option: str(given_file)})
    assert result["ok"] is True and result["status"] == "ready_for_review"
    assert result[check]["status"] == "failed"
    assert result[check].get("changes", result[check].get("findings")) == []
    assert [error["check"] for error in result["content_check_errors"]] == [check]


@pytest.mark.parametrize(
    ("encoding", "name"),
    [("euc-kr", "가나다물산"), ("cp949", "똠방각하")],  # 똠 is in CP949 and not in EUC-KR
)
def test_locked_text_saved_in_a_korean_code_page_is_read(
    tmp_path: Path, encoding: str, name: str
) -> None:
    body = (
        f"# 1. 개요\n\n{name} 주식회사는 가상의 상호이다.\n\n"
        "본 건에 있어서는 가상의 조건만 적는다.\n"
    )
    wording = (
        f"{name} 주식회사는 가상의 상호이다.\r\n"
        "본 건에 있어서는 가상의 조건만 적는다.\r\n"
        f"{name} 주식회사는 실제 상호이다.\r\n"
    )
    (tmp_path / "locked.txt").write_bytes(wording.encode(encoding))
    result = run(tmp_path, "doc", body, locked_text=str(tmp_path / "locked.txt"))
    assert result["ok"] is True and result["content_check_errors"] == []
    entry = result["locked_text"]
    assert (entry["status"], entry["checked"]) == ("checked", 3)
    assert [
        (finding["kind"], finding["line"], finding["text"]) for finding in entry["findings"]
    ] == [("missing", 3, f"{name} 주식회사는 실제 상호이다.")]
    # Locked wording is still not read for prose points (`에 있어서`).
    assert result["prose_style"] == []


def test_utf_16_is_not_guessed_where_an_encoding_detector_is_installed(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    # The plugin runtime installs charset-normalizer, which reads UTF-16.
    class Guess:
        encoding = "utf_16"

        def __init__(self, raw: bytes) -> None:
            self.text = raw.decode("utf-16")

        def __str__(self) -> str:
            return self.text

    detector = types.ModuleType("charset_normalizer")
    detector.from_bytes = lambda raw: types.SimpleNamespace(best=lambda: Guess(raw))
    monkeypatch.setitem(sys.modules, "charset_normalizer", detector)
    (tmp_path / "locked.txt").write_bytes("조기 상환 수수료는 없다.\n".encode("utf-16"))
    (tmp_path / "checks.json").write_bytes('{"required": ["담보"]}'.encode("utf-16"))
    result = run(
        tmp_path,
        "doc",
        FIRST,
        locked_text=str(tmp_path / "locked.txt"),
        document_checks=str(tmp_path / "checks.json"),
    )
    assert result["ok"] is True and result["status"] == "ready_for_review"
    assert result["locked_text"]["status"] == result["required_items"]["status"] == "failed"
    assert [(error["check"], error["code"]) for error in result["content_check_errors"]] == [
        ("locked_text", "UnicodeDecodeError"),
        ("document_checks", "UnicodeDecodeError"),
    ]


def test_utf_16_of_latin_text_without_a_byte_order_mark_is_not_read_as_a_korean_code_page(
    tmp_path: Path,
) -> None:
    # Every second byte is NUL, which EUC-KR decodes without complaint.
    (tmp_path / "locked.txt").write_bytes("Early repayment carries no fee.\n".encode("utf-16-le"))
    (tmp_path / "checks.json").write_bytes('{"required": ["Security"]}'.encode("utf-16-le"))
    result = run(
        tmp_path,
        "doc",
        FIRST,
        locked_text=str(tmp_path / "locked.txt"),
        document_checks=str(tmp_path / "checks.json"),
    )
    assert result["ok"] is True
    assert result["locked_text"]["status"] == result["required_items"]["status"] == "failed"
    assert [(error["check"], error["code"]) for error in result["content_check_errors"]] == [
        ("locked_text", "UnicodeDecodeError"),
        ("document_checks", "UnicodeDecodeError"),
    ]


def test_an_unsafe_earlier_package_is_not_opened(tmp_path: Path) -> None:
    earlier = run(tmp_path, "v1", FIRST)
    unsafe = tmp_path / "unsafe.docx"
    with ZipFile(earlier["output"]["path"]) as package, ZipFile(unsafe, "w") as copy:
        for name in package.namelist():
            blob = package.read(name)
            if name == "word/document.xml":
                declaration = b'<!DOCTYPE probe [<!ENTITY probe "PROBE_TEXT">]>'
                head, _, rest = blob.partition(b"?>")
                blob = head + b"?>" + declaration + rest
            copy.writestr(name, blob)
    result = run(tmp_path, "v2", SECOND, previous_docx=str(unsafe))
    assert result["ok"] is True and result["text_changes"]["status"] == "failed"
    (error,) = result["content_check_errors"]
    assert error["check"] == "text_changes"
    assert "XML part cannot be read safely: /word/document.xml" in error["message"]


@pytest.mark.parametrize("option", ["previous_docx", "locked_text"])
def test_a_given_file_inside_the_output_directory_is_refused(tmp_path: Path, option: str) -> None:
    source = tmp_path / "doc.md"
    source.write_text(FRONT + FIRST, encoding="utf-8")
    output = tmp_path / "render-01"
    result = render_document(str(source), str(output), **{option: str(output / "given.docx")})
    assert result["ok"] is False and not output.exists()
    assert result["diagnostics"][0]["message"] == "Output directory must not contain an input file"


def test_the_command_line_takes_both_options(tmp_path: Path, capsys: pytest.CaptureFixture) -> None:
    earlier = run(tmp_path, "v1", FIRST)
    (tmp_path / "v2.md").write_text(FRONT + SECOND, encoding="utf-8")
    (tmp_path / "locked.txt").write_text("조기 상환 수수료는 없다.\n", encoding="utf-8")
    capsys.readouterr()
    code = main(
        [
            str(tmp_path / "v2.md"),
            "--output-dir",
            str(tmp_path / "render-cli"),
            "--previous-docx",
            earlier["output"]["path"],
            "--locked-text",
            str(tmp_path / "locked.txt"),
        ]
    )
    printed = json.loads(capsys.readouterr().out)
    assert code == 0 and printed["ok"] is True
    assert printed["text_changes"]["changes"] == SEEDED_CHANGES
    assert [finding["kind"] for finding in printed["locked_text"]["findings"]] == ["missing"]
    saved = json.loads((tmp_path / "render-cli" / "result.json").read_text(encoding="utf-8"))
    assert saved["text_changes"] == printed["text_changes"]
    assert saved["locked_text"] == printed["locked_text"]


def test_a_check_that_raises_is_recorded_and_the_other_still_runs(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    earlier = run(tmp_path, "v1", FIRST)
    (tmp_path / "locked.txt").write_text("조기 상환 수수료는 없다.\n", encoding="utf-8")

    def broken(previous, current):
        raise RuntimeError("가상 오류")

    monkeypatch.setattr(content_checks, "text_changes", broken)
    result = run(
        tmp_path,
        "v2",
        SECOND,
        previous_docx=earlier["output"]["path"],
        locked_text=str(tmp_path / "locked.txt"),
    )
    assert result["ok"] is True
    assert result["text_changes"]["status"] == "failed" and result["text_changes"]["changes"] == []
    assert result["content_check_errors"] == [
        {"check": "text_changes", "code": "RuntimeError", "message": "가상 오류"}
    ]
    assert result["locked_text"]["status"] == "checked"
    assert [finding["line"] for finding in result["locked_text"]["findings"]] == [1]


def test_the_functions_read_documents_without_changing_them(tmp_path: Path) -> None:
    earlier = run(tmp_path, "v1", FIRST)
    later = run(tmp_path, "v2", SECOND)
    old, new = Document(earlier["output"]["path"]), Document(later["output"]["path"])

    def saved(document) -> bytes:
        stream = io.BytesIO()
        document.save(stream)
        with ZipFile(stream) as package:
            return package.read("word/document.xml")

    before = (saved(old), saved(new))
    assert text_changes(old, new) == SEEDED_CHANGES
    assert locked_text(new, "조기 상환 수수료는 1%이다.")[0] == []
    assert (saved(old), saved(new)) == before
