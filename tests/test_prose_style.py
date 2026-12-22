"""Genre-neutral prose points in the runner's result (hangeul-gosu H5); fictional data only.

`prose_style` lists a closed set of wording points that hold for any Korean
business document. It is advice: it never changes `ok` or the document, and
it does not read code, quoted text, locked wording or house text. Every
document here is parsed and rendered by the real runner.
"""

import time
from pathlib import Path

import pytest
from docx import Document

from prose_checks import prose_style
from scripts.agent_render import render_document
from scripts.sample_corpus import PROJECT_ROOT, render_corpus

FRONT = "---\nprofile: business-report\ntitle: 가상 검토\n---\n\n# 1. 검토\n\n"
# The review's reproduction (§H5), without the lines whose rules are not taken.
REVIEW = (
    "이번 사업은 단순한 지원이 아니라 학교 문화를 바꾸는 여정이다 — 촘촘한 지원이 필요하다!\n\n"
    "학부모 연수는 12월에 운영되어지며 대상은 전체 학부모이다.\n\n"
    "지원에 있어서 다양한 방법을 필요로 한다.\n"
)


def run(tmp_path: Path, body: str, front: str = FRONT, name: str = "doc", **options) -> dict:
    tmp_path.mkdir(parents=True, exist_ok=True)
    source = tmp_path / f"{name}.md"
    source.write_text(front + body, encoding="utf-8")
    result = render_document(str(source), str(tmp_path / f"render-{name}"), **options)
    assert result["ok"], result["diagnostics"]
    assert result["content_check_errors"] == []
    return result


def found(tmp_path: Path, body: str, **options) -> list[tuple[str, str]]:
    return [
        (entry["rule"], entry.get("text", ""))
        for entry in run(tmp_path, body, **options)["prose_style"]
    ]


def test_the_review_lines_give_one_entry_for_each_rule(tmp_path: Path) -> None:
    entries = run(tmp_path, REVIEW)["prose_style"]
    assert [(entry["rule"], entry["text"]) for entry in entries] == [
        ("dash", "—"),
        ("exclamation", "!"),
        ("contrast_frame", "단순한 지원이 아니라"),
        ("double_passive", "되어지"),
        ("translated_phrase", "에 있어서"),
        ("translated_phrase", "을 필요로 한"),
    ]
    first = entries[0]
    assert (first["part"], first["heading"]) == ("body", "1. 검토")
    assert "여정이다 — 촘촘한" in first["context"] and first["reason"].startswith("a dash inside")


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("결과가 보여진다고 한다.", [("double_passive", "보여진")]),
        ("그렇게 쓰여졌다.", [("double_passive", "쓰여졌")]),
        ("계약에 담겨져 있다.", [("double_passive", "담겨져")]),
        ("새로 열려진 계좌로 입금한다.", [("double_passive", "열려진")]),
        ("기존 계좌는 닫혀졌다.", [("double_passive", "닫혀졌")]),
        ("자금이 한 계좌에 모여진다.", [("double_passive", "모여진")]),
        ("금리 조건이 바뀌어졌다.", [("double_passive", "바뀌어졌")]),
        ("담보로 놓여진 자산이다.", [("double_passive", "놓여진")]),
        ("대주에게 있어서는 중요하다.", [("translated_phrase", "에게 있어서는")]),
        ("추가 자금을 필요로 함.", [("translated_phrase", "을 필요로 함")]),
        ("금리가 올랐다―차주의 부담이 커졌다.", [("dash", "―")]),
        ("기한 내에 상환하여 주시기 바랍니다！", [("exclamation", "！")]),
        ("일정을 확인하세요 😀 감사합니다.", [("emoji", "😀")]),
        ("단순히 금리가 아니라 구조를 본다.", [("contrast_frame", "단순히 금리가 아니라")]),
    ],
)
def test_each_rule_reads_its_forms(tmp_path: Path, text: str, expected: list) -> None:
    assert found(tmp_path, text + "\n") == expected


@pytest.mark.parametrize(
    "text",
    [
        "대출이 실행되어 지금까지 유지된다.",  # `되어 지금`: two words
        "결과를 보여 주었다.",
        "계좌는 열려 있다.",  # a plain passive
        "창구는 닫혀 있고 자금은 한 계좌에 모여 있다.",
        "금리 조건이 바뀌어 지금은 다르다.",  # `바뀌어 지금`: two words
        "담보로 놓여 있는 자산이다.",
        "담보는 차주의 본점에 있어 점검이 쉽다.",  # `에 있어`: is at
        "자금이 필요하다. 승인이 필요로 된다고 보지 않는다.",
        "기간은 2026—2028년이다.",  # a range of numbers
        "금액 — 100억원",  # a label and its text
        "① 집금 단계 — 매출처 지급금은 지정 집금계좌로 수취한다.",
        "조건은 a != b 이다.",
        "△ 표시는 감소, ✓ 표시는 충족, ※ 표시는 주석이다.",
        "단순한 구조이다. 복잡하지 않다.",
        "매출이 12% 늘었다.",
    ],
)
def test_text_outside_the_rules_lists_nothing(tmp_path: Path, text: str) -> None:
    assert found(tmp_path, text + "\n") == []


def test_code_and_quoted_text_are_not_read(tmp_path: Path) -> None:
    body = (
        "약정서는 “차주는 자금을 필요로 한다!”라고 적는다.\n\n"
        "원문은 「지원에 있어서 방법을 필요로 한다」이다.\n\n"
        "명령은 `운영되어지며!`이다.\n\n"
        "```\n지원에 있어서 — 필요로 한다!\n```\n"
    )
    assert found(tmp_path, body) == []


def test_locked_wording_is_not_read(tmp_path: Path) -> None:
    locked = tmp_path / "locked.txt"
    tmp_path.mkdir(parents=True, exist_ok=True)
    locked.write_text("지원에 있어서 다양한 방법을 필요로 한다.\n", encoding="utf-8")
    without = found(tmp_path, REVIEW, name="without")
    with_locked = found(tmp_path, REVIEW, name="with", locked_text=str(locked))
    assert ("translated_phrase", "에 있어서") in without
    assert [entry for entry in without if entry not in with_locked] == [
        ("translated_phrase", "에 있어서"),
        ("translated_phrase", "을 필요로 한"),
    ]


def test_house_text_is_not_read(tmp_path: Path) -> None:
    tmp_path.mkdir(parents=True, exist_ok=True)
    (tmp_path / "house.yaml").write_text(
        "prepared_by: 라마바은행 가상팀\n"
        "disclaimer: 본 조건은 심사에 있어서 변경될 수 있으며 승인을 필요로 한다!\n",
        encoding="utf-8",
    )
    front = (
        "---\nprofile: term-sheet\ntitle: 가상 대출 조건\nhouse: house.yaml\n---\n\n## 1. 조건\n\n"
    )
    result = run(tmp_path, "| 구분 | 내용 |\n|---|---|\n| 금리 | 연 4.50% |\n", front)
    assert result["prose_style"] == []
    # The same words written by the author are listed.
    body = "본 조건은 심사에 있어서 변경될 수 있다.\n"
    assert found(tmp_path, body, name="own") == [("translated_phrase", "에 있어서")]


MIXED = (
    "| 구분 | 내용 |\n|---|---|\n"
    "| 금리 | 기준금리에 가산금리를 더하여 정한다. |\n"
    "| 상환 | 만기에 원금 전액을 일시 상환함 |\n"
    "| 담보 | 예금반환채권에 대한 신탁을 설정한다 |\n"
    "| 비고 | 해당 없음 |\n"
)


def test_a_table_that_mixes_endings_is_listed_once(tmp_path: Path) -> None:
    (entry,) = run(tmp_path, MIXED)["prose_style"]
    assert entry == {
        "rule": "mixed_endings",
        "part": "body",
        "heading": "1. 검토",
        "columns": [2],
        "sentences": 2,
        "nominal": 1,
        "examples": ["기준금리에 가산금리를 더하여 정한다.", "만기에 원금 전액을 일시 상환함"],
        "reason": "a table column ends its cells both as sentences and as nominal "
        "phrases; use one ending in the column",
    }


@pytest.mark.parametrize(
    "table",
    [
        MIXED.replace("일시 상환함", "일시 상환한다"),  # sentences only
        MIXED.replace("정한다.", "정함").replace("설정한다", "설정함"),  # nominal only
        "| 구분 | 내용 |\n|---|---|\n| 금리 | 기준금리에 가산금리를 더한다. |\n| 상환 | 만기에 일시 상환함 |\n",
    ],
)
def test_a_table_with_one_ending_or_two_cells_lists_nothing(tmp_path: Path, table: str) -> None:
    assert run(tmp_path, table)["prose_style"] == []


def test_two_tables_are_judged_apart(tmp_path: Path) -> None:
    one = "| 구분 | 내용 |\n|---|---|\n| 금리 | 기준금리에 가산금리를 더하여 정한다. |\n| 담보 | 신탁을 설정하여 담보로 한다. |\n"
    two = "| 구분 | 내용 |\n|---|---|\n| 상환 | 만기에 원금 전액을 일시 상환함 |\n| 비용 | 차주가 모든 비용을 부담함 |\n"
    assert run(tmp_path, one + "\n문단이다.\n\n" + two)["prose_style"] == []


def test_a_label_column_beside_a_sentence_column_is_not_listed(tmp_path: Path) -> None:
    # Labels that happen to end in 임 or 함 (`책임`, `포함`) are no nominal sentences.
    table = (
        "| 항목 | 내용 |\n|---|---|\n"
        "| 선순위 대출 원리금 상환 책임 | 차주는 만기에 원금을 일시 상환한다. |\n"
        "| 시공사의 책임준공 의무 포함 | 시공사는 준공 기한을 지켜야 한다. |\n"
        "| 신탁 수익권에 대한 질권 설정임 | 대주를 위하여 질권을 설정한다. |\n"
    )
    assert run(tmp_path, table)["prose_style"] == []


def test_the_columns_that_mix_are_named_and_only_their_cells_counted(tmp_path: Path) -> None:
    table = (
        "| 항목 | 차주의 의무 | 대주의 권리 |\n|---|---|---|\n"
        "| 선순위 대출 원리금 상환 책임 | 만기에 원금을 일시 상환한다. | 기한의 이익을 상실시킬 수 있음 |\n"
        "| 시공사의 책임준공 의무 포함 | 준공 기한을 반드시 지키도록 함 | 손해배상을 청구할 수 있다. |\n"
        "| 신탁 수익권에 대한 질권 설정임 | 대주를 위하여 질권을 설정한다. | 질권을 실행하여 변제에 충당함 |\n"
    )
    (entry,) = run(tmp_path, table)["prose_style"]
    assert (entry["rule"], entry["columns"]) == ("mixed_endings", [2, 3])
    assert (entry["sentences"], entry["nominal"]) == (3, 3)
    assert entry["examples"] == ["만기에 원금을 일시 상환한다.", "준공 기한을 반드시 지키도록 함"]


def test_fewer_than_three_judged_cells_in_a_column_list_nothing(tmp_path: Path) -> None:
    table = (
        "| 구분 | 내용 | 비고 |\n|---|---|---|\n"
        "| 금리 | 기준금리에 가산금리를 더하여 정한다. | 분기마다 다시 정하기로 한다. |\n"
        "| 상환 | 만기에 원금 전액을 일시 상환함 | 해당 없음 |\n"
    )
    assert run(tmp_path, table)["prose_style"] == []


SPANS = FRONT.replace("---\n\n", "tables:\n  - spans: true\n---\n\n", 1)
MERGED_ACROSS = (
    "| 구분 | 내용 | 비고 |\n|---|---|---|\n"
    "| 금리 | 기준금리에 가산금리를 더하여 정한다. | 해당 없음 |\n"
    "| 상환 | 만기에 원금 전액을 일시 상환한다. | 해당 없음 |\n"
    "| 담보 | 예금반환채권에 대한 신탁을 설정하기로 함 | << |\n"
)


def test_a_cell_merged_across_columns_belongs_to_no_column(tmp_path: Path) -> None:
    assert run(tmp_path, MERGED_ACROSS, SPANS, name="merged")["prose_style"] == []
    apart = MERGED_ACROSS.replace("<<", "해당 없음")
    (entry,) = run(tmp_path, apart, SPANS, name="apart")["prose_style"]
    assert (entry["columns"], entry["sentences"], entry["nominal"]) == ([2], 2, 1)


def test_a_cell_merged_down_counts_once_in_its_column(tmp_path: Path) -> None:
    table = (
        "| 구분 | 내용 |\n|---|---|\n"
        "| 금리 | 기준금리에 가산금리를 더하여 정한다. |\n"
        "| 상환 | ^^ |\n"
        "| 담보 | 만기에 원금 전액을 일시 상환함 |\n"
        "| 비용 | 차주가 모든 비용을 부담하도록 함 |\n"
    )
    (entry,) = run(tmp_path, table, SPANS)["prose_style"]
    assert (entry["columns"], entry["sentences"], entry["nominal"]) == ([2], 1, 2)


def test_the_list_never_changes_ok_and_is_always_there(tmp_path: Path) -> None:
    clean = run(tmp_path, "문단이다.\n", name="clean")
    listed = run(tmp_path, REVIEW, name="listed")
    assert clean["prose_style"] == [] and len(listed["prose_style"]) == 6
    assert (listed["ok"], listed["status"], listed["diagnostics"]) == (True, "ready_for_review", [])


def test_no_repository_sample_is_listed(tmp_path: Path) -> None:
    for path in render_corpus(tmp_path / "corpus", PROJECT_ROOT):
        assert prose_style(Document(str(path))) == [], path.name


def test_a_long_document_is_read_in_linear_time() -> None:
    document = Document()
    for index in range(20_000):
        document.add_paragraph(
            f"가상 문단 {index}은 단순한 "
            + "가" * 60
            + " 지원에 있어서 방법을 필요로 한다 — 그렇다!"
        )
    document.add_paragraph("단순한 " + "나 " * 200_000)
    excluded = ["확정된 문단 " + str(index) + "의 글이다" for index in range(2_000)]
    started = time.perf_counter()
    entries = prose_style(document, excluded)
    assert time.perf_counter() - started < 60
    assert len(entries) == 20_000 * 4
