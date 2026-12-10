"""Office-letter notation and defined short names (hangeul-gosu review H3, H4).

The runner lists an office letter's dates, times, amounts and attachment
lines that differ from the 편람 notation (`office_notation`), and a long name
written again after `(이하 “X”)` defined a short one (`abbreviation_reuse`).
Both read the saved DOCX as Word shows it, only in the runner's result (owner
decision HD3, 2026-12-09), and never change `ok` or the document. Each
seeded finding is asserted on its own, never as a count alone.
"""

import json
import time
import unicodedata
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

import content_checks
from content_checks import _hangul_amount, abbreviation_reuse, office_notation
from ib_renderer import IBDocumentRenderer
from md_parser import parse_markdown_file
from scripts import agent_render
from scripts.agent_render import render_document
from scripts.sample_corpus import PROJECT_ROOT, sample_cases

LETTER = """---
profile: office-letter
title: 운영 결과 보고
recipients: 내부결재
sender:
  organization: 가상기관
---

"""

# The reproduction of the review (§H3): IB passed it with nothing reported.
REVIEW_H3 = (
    LETTER
    + """1. 관련: 가상기관-1234(2026.3.2.)
2. 2026학년도 운영 결과를 다음과 같이 보고합니다.
    1. 운영 기간: 2026. 03. 02.~2026. 12. 31
    2. 협의회 일시: 2026년 12월 10일 오후 3시
    3. 집행액: 금5,000,000원

첨부: 운영 결과 보고서 1부.
"""
)

# The reproduction of the review (§H4): two long names written again.
REVIEW_H4 = """---
profile: plain
---
가나다물산 주식회사(이하 “회사”)는 라마바은행 신탁부(이하 “수탁자”)에 집금계좌 예금반환채권을 신탁한다.

가나다물산 주식회사는 매 분기 말 집금 현황을 라마바은행 신탁부에 통지한다.
"""

# What the review letter lists, in order.
REVIEW_H3_FINDINGS = [
    ("date", "2026.3.2.", "2026. 3. 2."),
    ("date", "2026. 03. 02.", "2026. 3. 2."),
    ("date", "2026. 12. 31", "2026. 12. 31."),
    ("date", "2026년 12월 10일", "2026. 12. 10."),
    ("time", "오후 3시", "15:00"),
    ("amount", "금5,000,000원", "금5,000,000원(금오백만원)"),
    ("attachment", "첨부", "붙임"),
]

DATE_REASON = (
    "write a date as digits each followed by a period, with a space after each "
    "period but the last and no leading zero"
)


def render(tmp_path: Path, text: str, profile: str | None = None) -> dict:
    tmp_path.mkdir(parents=True, exist_ok=True)
    source = tmp_path / "draft.md"
    source.write_text(text, encoding="utf-8")
    return render_document(str(source), str(tmp_path / "render-01"), profile)


def notation(tmp_path: Path, body: str) -> list[tuple[str, str, str | None]]:
    result = render(tmp_path, LETTER + body)
    assert result["ok"], result["diagnostics"]
    assert result["content_check_errors"] == []
    return [(item["rule"], item["text"], item["expected"]) for item in result["office_notation"]]


def reused(tmp_path: Path, body: str) -> list[tuple[str, str]]:
    result = render(tmp_path, "---\nprofile: plain\n---\n" + body)
    assert result["ok"], result["diagnostics"]
    assert result["content_check_errors"] == []
    return [(item["name"], item["short"]) for item in result["abbreviation_reuse"]]


def document_of(*paragraphs: str):
    """A document with one paragraph per text, built without the engine."""
    document = Document()
    for text in paragraphs:
        document.add_paragraph(text)
    return document


def listed(findings: list[dict]) -> list[tuple]:
    """Each finding as a tuple of its rule, text and expected form (H3) or its
    name and short name (H4)."""
    return [
        (item["rule"], item["text"], item["expected"])
        if "rule" in item
        else (item["name"], item["short"])
        for item in findings
    ]


# ═══════════════════════════════════════════════════════════════════════════════
# OFFICE-LETTER NOTATION (H3)
# ═══════════════════════════════════════════════════════════════════════════════


def test_the_review_letter_lists_each_finding_and_stays_ok(tmp_path: Path) -> None:
    result = render(tmp_path, REVIEW_H3)
    assert result["ok"] and result["status"] == "ready_for_review"
    findings = [
        (item["rule"], item["text"], item["expected"]) for item in result["office_notation"]
    ]
    assert findings == REVIEW_H3_FINDINGS
    first, *_, last = result["office_notation"]
    assert first == {
        "rule": "date",
        "text": "2026.3.2.",
        "expected": "2026. 3. 2.",
        "reason": DATE_REASON,
        "heading": None,
        "context": "관련: 가상기관-1234(2026.3.2.)",
    }
    assert last["context"] == "첨부: 운영 결과 보고서 1부. 끝."
    assert result["unresolved_markers"] == [] and result["abbreviation_reuse"] == []
    assert result["audit"]["warnings"] == [] and result["content_check_errors"] == []


def test_each_rule_gives_its_reason_and_heading(tmp_path: Path) -> None:
    body = (
        "## 집행 내역\n\n"
        "1. 관련: 2026.3.2.\n"
        "2. 기간: 2026. 3. 2. ~ 2026. 12. 31.\n"
        "3. 일시: 2026년 12월 10일 오후 3시\n"
        "4. 마감: 9:00\n"
        "5. 지원액: 금113,560원(금일십일만삼천오백원), 잔액: 금3,000,000원\n\n"
        "첨부: 보고서 1부.\n"
    )
    result = render(tmp_path, LETTER + body)
    assert result["ok"], result["diagnostics"]
    assert [
        (item["rule"], item["text"], item["expected"], item["reason"], item["heading"])
        for item in result["office_notation"]
    ] == [
        ("date", "2026.3.2.", "2026. 3. 2.", DATE_REASON, "집행 내역"),
        ("range", " ~ ", "~", "join the tilde of a period to the dates on both sides", "집행 내역"),
        (
            "date",
            "2026년 12월 10일",
            "2026. 12. 10.",
            "this letter also writes dates in digits; use one form",
            "집행 내역",
        ),
        ("time", "오후 3시", "15:00", "write a time in 24 hours as HH:MM", "집행 내역"),
        ("time", "9:00", "09:00", "write a time in 24 hours as HH:MM", "집행 내역"),
        (
            "amount",
            "금113,560원(금일십일만삼천오백원)",
            "금113,560원(금일십일만삼천오백육십원)",
            "the reading in Hangul does not match the amount in digits",
            "집행 내역",
        ),
        (
            "amount",
            "금3,000,000원",
            "금3,000,000원(금삼백만원)",
            "follow an amount with its reading in Hangul in parentheses",
            "집행 내역",
        ),
        (
            "attachment",
            "첨부",
            "붙임",
            "list attachments under the frontmatter `attachments:`; "
            "the letter writes them after `붙임`",
            "집행 내역",
        ),
    ]


def test_only_office_letters_are_checked(tmp_path: Path) -> None:
    result = render(tmp_path, REVIEW_H3.replace("office-letter", "business-report"))
    assert result["ok"] and result["profile"] == "business-report"
    assert result["office_notation"] == []


def test_the_profile_override_decides_which_letters_are_checked(tmp_path: Path) -> None:
    plain = render(
        tmp_path / "to-letter",
        "---\nprofile: plain\ntitle: 운영 결과 보고\nrecipients: 내부결재\n"
        "sender:\n  organization: 가상기관\n---\n관련: 2026.3.2.\n",
        "office-letter",
    )
    assert plain["ok"] and plain["profile"] == "office-letter"
    assert [(item["rule"], item["text"]) for item in plain["office_notation"]] == [
        ("date", "2026.3.2.")
    ]
    letter = render(tmp_path / "from-letter", REVIEW_H3, "business-report")
    assert letter["ok"] and letter["profile"] == "business-report"
    assert letter["office_notation"] == []


def test_the_handbook_notation_lists_nothing(tmp_path: Path) -> None:
    body = (
        "1. 운영 기간: 2026. 3. 2.(월)~12. 31.(목)\n"
        "2. 협의회 일시: 2026. 12. 10.(목) 15:00~17:30, 09:00\n"
        "3. 집행액: 금113,560원(금일십일만삼천오백육십원)\n"
        "4. 대상 월: 2026. 12.\n"
    )
    assert notation(tmp_path, body) == []


@pytest.mark.parametrize(
    ("line", "findings"),
    [
        # Month, day and year outside their ranges are no date.
        ("날짜: 2026.13.2. 1899.3.2. 2026.3.32.", []),
        ("기준일: 2026.3.2 기준", [("date", "2026.3.2", "2026. 3. 2.")]),
        ("기한: 2026. 12. 31까지", [("date", "2026. 12. 31", "2026. 12. 31.")]),
        # A counter after the last number makes it no date.
        ("대상: 2025. 3/4분기 실적", []),
        ("점검: 2026. 10. 2주차", []),
        ("회의: 2026. 3. 1차 회의", []),
        ("학기: 2026. 1학기", []),
        # So does a list or range of counted numbers after it.
        ("대상: 2026. 3·4분기, 2027. 1·2주차 실적", []),
        ("대상: 2026. 3~4분기, 2026. 1, 2학기", []),
        ("버전: v2025.10.01", []),
        # The second date of a period without its year.
        (
            "기간: 2026.3.2.~12.31.",
            [("date", "2026.3.2.", "2026. 3. 2."), ("date", "12.31.", "12. 31.")],
        ),
        ("기간: 2026. 3. 2.(월)~12.31.(목)", [("date", "12.31.", "12. 31.")]),
        ("일시: 2026. 12. 10.~11. 15:00", []),
        # A date written with no-break spaces is the 편람 form.
        ("회의는 2026. 3. 2.(월) 개최하였습니다.", []),
    ],
)
def test_dates_in_digits(tmp_path: Path, line: str, findings: list) -> None:
    assert notation(tmp_path, line + "\n") == findings


@pytest.mark.parametrize(
    ("line", "findings"),
    [
        ("기한: 2026년 9월 25일(금)", []),
        (
            "기한: 2026년 9월 25일(금), 접수: 2026. 9. 1.",
            [("date", "2026년 9월 25일", "2026. 9. 25.")],
        ),
        ("기한: 12월 10일(목)까지, 접수: 2026. 11. 1.", [("date", "12월 10일", "12. 10.")]),
        ("기간: 2026년 12월부터, 접수: 2026. 11. 1.", [("date", "2026년 12월", "2026. 12.")]),
        ("대상: 12월 결산, 3개월 10일, 접수: 2026. 11. 1.", []),
        # Numbers that only look like a date in digits do not mix the forms.
        ("대상: 2026. 1학기, 2026년 2월 27일", []),
        ("대상: 2026. 3·4분기, 2027년 1월 15일까지", []),
        # A time or another number may follow a spelled date.
        (
            "설명회: 2026년 12월 10일 14:00, 접수: 2026. 11. 1.",
            [("date", "2026년 12월 10일", "2026. 12. 10.")],
        ),
        ("회의: 12월 10일 2차 회의, 접수: 2026. 11. 1.", [("date", "12월 10일", "12. 10.")]),
    ],
)
def test_a_spelled_date_is_listed_only_beside_a_date_in_digits(
    tmp_path: Path, line: str, findings: list
) -> None:
    assert notation(tmp_path, line + "\n") == findings


@pytest.mark.parametrize(
    ("line", "findings"),
    [
        ("기간: 2026. 3. 2. ~ 2026. 12. 31.", [("range", " ~ ", "~")]),
        ("기간: 2026. 3. 2.(월) ~ 2026. 12. 31.(목)", [("range", " ~ ", "~")]),
        ("시간: 14:00 ~ 16:00", [("range", " ~ ", "~")]),
        ("기간: 2026. 3. 2. ～ 12. 31.", [("range", " ～ ", "～")]),
        ("기간: 2027. 2. 1.(월요일) ~ 2. 5.(금요일)", [("range", " ~ ", "~")]),
        ("기간: 2026. 3. 2. (월) ~ 6. 30. (화)", [("range", " ~ ", "~")]),
        ("배율: 3.5 ~ 4.0배", []),
    ],
)
def test_a_spaced_tilde_is_listed(tmp_path: Path, line: str, findings: list) -> None:
    assert notation(tmp_path, line + "\n") == findings


@pytest.mark.parametrize(
    ("written", "expected"),
    [
        ("오전 9시 30분", "09:30"),
        ("오후 12시", "12:00"),
        ("오전 12시", "00:00"),
        ("오후 3:30", "15:30"),
        ("9:00", "09:00"),
        ("오후 3시 반", "15:30"),
        ("3:30 PM", "15:30"),
        ("11:00 PM", "23:00"),
        ("3:30 P.M.", "15:30"),
        ("A.M. 9:00", "09:00"),
        ("오후 13시", None),
    ],
)
def test_a_time_is_listed_with_its_24_hour_form(
    tmp_path: Path, written: str, expected: str | None
) -> None:
    assert notation(tmp_path, f"일시: {written} 회의\n") == [("time", written, expected)]


@pytest.mark.parametrize(
    ("line", "findings"),
    [
        ("일시: 오전 9시반부터", [("time", "오전 9시반", "09:30")]),
        # `반` that starts another word is no half hour.
        ("일시: 오후 3시 반드시 참석", [("time", "오후 3시", "15:00")]),
        ("물품은 오후 2시 반입 예정", [("time", "오후 2시", "14:00")]),
        # `반` before a particle, the copula or their endings is half past.
        ("접수는 오후 5시 반까지만 받습니다.", [("time", "오후 5시 반", "17:30")]),
        ("시작은 오후 3시 반입니다.", [("time", "오후 3시 반", "15:30")]),
        ("상담은 오전 10시 반에서 11시 사이", [("time", "오전 10시 반", "10:30")]),
        ("시작이 오후 3시 반이므로 미리 오십시오.", [("time", "오후 3시 반", "15:30")]),
        # The end of a range is the first clock time not before its start.
        ("일시: 오후 2:00~4:00", [("time", "오후 2:00", "14:00"), ("time", "4:00", "16:00")]),
        ("일시: 오전 11:00~1:00", [("time", "오전 11:00", "11:00"), ("time", "1:00", "13:00")]),
        ("일시: 오후 11:00~1:00", [("time", "오후 11:00", "23:00"), ("time", "1:00", None)]),
        # An end with a 10 or 11 hour is listed only when its form differs.
        ("점검: 오후 7:00~10:00", [("time", "오후 7:00", "19:00"), ("time", "10:00", "22:00")]),
        ("교육: 오전 9:00~11:00", [("time", "오전 9:00", "09:00")]),
        ("점검: 오후 11:00~10:00", [("time", "오후 11:00", "23:00")]),
        # Elsewhere beside a half of the day, the form is not worked out.
        ("일정: 오전 9시 시작, 2:00 종료", [("time", "오전 9시", "09:00"), ("time", "2:00", None)]),
        ("일시: 2:00~4:00 PM", [("time", "2:00", None), ("time", "4:00 PM", "16:00")]),
        ("두 차례: 9:30,13:30", [("time", "9:30", "09:30")]),
        # A particulate size, a map scale and a duration are no time.
        ("PM10 시료 채취 결과", []),
        ("축척 1:25,000 지형도, 1:10,000", []),
        ("오후 3시간 운영", []),
    ],
)
def test_times(tmp_path: Path, line: str, findings: list) -> None:
    assert notation(tmp_path, line + "\n") == findings


def test_numbers_that_are_no_date_or_time_are_not_listed(tmp_path: Path) -> None:
    body = "회계 기간 2025.12 기준, 규정 2026.3.2.1 항, 오후 3시간 운영, 임금 5,000,000원\n"
    assert notation(tmp_path, body) == []


@pytest.mark.parametrize(
    ("line", "findings"),
    [
        ("수수료: 금500원", [("amount", "금500원", "금500원(금오백원)")]),
        ("한도: 금 5,000만원", [("amount", "금 5,000만원", "금5,000만원(금오천만원)")]),
        (
            "총액: 일금 5,000,000원",
            [("amount", "일금 5,000,000원", "금5,000,000원(금오백만원)")],
        ),
        # The expected form groups the digits and leaves no space.
        ("집행액: 금5000원", [("amount", "금5000원", "금5,000원(금오천원)")]),
        ("집행액: 금 5,000원", [("amount", "금 5,000원", "금5,000원(금오천원)")]),
        # A parenthesis that is no reading does not stand for one.
        (
            "집행액: 금5,000,000원(부가가치세 포함)",
            [("amount", "금5,000,000원", "금5,000,000원(금오백만원)")],
        ),
        # Readings written in other ways are read by their value.
        ("지원액: 금113,560원(금 일십일만 삼천오백육십 원)", []),
        ("지원액: 금1,000,000원(금백만원)", []),
        ("지원액: 금3,000,000원(일금삼백만원정)", []),
        ("지원액: 금5,000,000원(금오백만원, 부가가치세 포함)", []),
        ("지원액: 금300억원(금삼백억원)", []),
        # `금` that is Friday, or a word ending in 금, is no amount.
        ("운영: 월~금 5,000원, 월·수·금 30,000원, 월, 화, 금 5,000원", []),
        ("임금 5,000,000원, 예금 500원, 통일금 500원", []),
        (
            "지급: 매월, 금 1,000,000원",
            [("amount", "금 1,000,000원", "금1,000,000원(금일백만원)")],
        ),
        ("집행액: 금0000원", [("amount", "금0000원", None)]),
        # The `일` of `1일` (per day) is not part of the amount.
        ("일비: 1인 1일 금 25,000원", [("amount", "금 25,000원", "금25,000원(금이만오천원)")]),
        ("연체료: 1일금 50,000원", [("amount", "금 50,000원", "금50,000원(금오만원)")]),
        # Several units, and 십/백/천 before them.
        ("사업비: 금 1억 2천만원", [("amount", "금 1억 2천만원", "금1억2천만원(금일억이천만원)")]),
        ("사업비: 금5천만원", [("amount", "금5천만원", "금5천만원(금오천만원)")]),
        (
            "사업비: 금 5억 3,000만원",
            [("amount", "금 5억 3,000만원", "금5억3,000만원(금오억삼천만원)")],
        ),
        ("사업비: 금 1억 2천만원(금일억이천만원)", []),
        (
            "사업비: 금 1억 2천만원(금일억삼천만원)",
            [
                (
                    "amount",
                    "금 1억 2천만원(금일억삼천만원)",
                    "금1억2천만원(금일억이천만원)",
                )
            ],
        ),
        # Units that do not descend give no form.
        ("한도: 금 1만 2만원", [("amount", "금 1만 2만원", None)]),
    ],
)
def test_amounts(tmp_path: Path, line: str, findings: list) -> None:
    assert notation(tmp_path, line + "\n") == findings


def test_an_amount_too_long_to_read_is_listed_without_a_form(tmp_path: Path) -> None:
    result = render(tmp_path, LETTER + "집행액: 금" + "1" * 4301 + "원\n")
    assert result["ok"] and result["status"] == "ready_for_review"
    assert result["content_check_errors"] == []
    assert [(item["rule"], item["expected"]) for item in result["office_notation"]] == [
        ("amount", None)
    ]


@pytest.mark.parametrize(
    ("amount", "reading"),
    [
        (113560, "일십일만삼천오백육십"),
        (5000000, "오백만"),
        (1000, "일천"),
        (10000, "일만"),
        (120000000, "일억이천만"),
        (1000000000000, "일조"),
        (0, None),
        (10**20, None),
    ],
)
def test_an_amount_is_read_in_hangul_digit_by_digit(amount: int, reading: str | None) -> None:
    assert _hangul_amount(amount) == reading


@pytest.mark.parametrize(
    ("line", "findings"),
    [
        ("첨부: 운영 결과 보고서 1부.", [("attachment", "첨부", "붙임")]),
        ("※ 첨부: 계획서 1부.", [("attachment", "첨부", "붙임")]),
        ("별첨 2: 명단 1부.", [("attachment", "별첨", "붙임")]),
        ("첨부한 자료를 검토하였습니다.", []),
    ],
)
def test_attachment_lines(tmp_path: Path, line: str, findings: list) -> None:
    assert notation(tmp_path, line + "\n") == findings


def test_a_footnote_mark_does_not_hide_a_reading(tmp_path: Path) -> None:
    body = (
        "1. 지원금은 금113,560원[^1](금일십일만삼천오백육십원)입니다.\n\n[^1]: 가상의 금액이다.\n"
    )
    assert notation(tmp_path, body) == []


def test_a_note_referenced_again_is_a_note_mark(tmp_path: Path) -> None:
    # The second and later references are NOTEREF fields that show the number.
    body = (
        "1. 지원금은 금100,000원[^1](금일십만원)이며, 추가분은 금200,000원[^1](금이십만원)입니다.\n"
        "2. 신청 기간은 2026. 3. 2.[^1]부터이고, 마감은 2026.3.20.[^1]입니다.\n\n"
        "[^1]: 부가가치세를 포함한다.\n"
    )
    assert notation(tmp_path, body) == [("date", "2026.3.20.", "2026. 3. 20.")]


def test_a_simple_noteref_field_is_a_note_mark() -> None:
    document = document_of("지원금은 금100,000원")
    paragraph = document.paragraphs[0]._p
    field = paragraph.makeelement(qn("w:fldSimple"), {qn("w:instr"): " NOTEREF _Ref_fn_1 \\f \\h "})
    run = field.makeelement(qn("w:r"), {})
    text = run.makeelement(qn("w:t"), {})
    text.text = "1"
    run.append(text)
    field.append(run)
    paragraph.append(field)
    document.paragraphs[0].add_run("(금일십만원)입니다.")
    assert office_notation(document) == []


@pytest.mark.parametrize(
    ("line", "findings"),
    [
        # `반` before the copula and its endings is half past.
        ("오후 3시 반이오니 참석하여 주시기 바랍니다.", [("time", "오후 3시 반", "15:30")]),
        ("회의 시작은 오후 3시 반이었습니다.", [("time", "오후 3시 반", "15:30")]),
        ("오후 3시 반이었음을 알려 드립니다.", [("time", "오후 3시 반", "15:30")]),
        ("오후 3시 반인데 늦지 마십시오.", [("time", "오후 3시 반", "15:30")]),
        ("오후 3시 반영", [("time", "오후 3시", "15:00")]),
        # `P.M` without its last period, `p. m.` with a space.
        ("회의는 3:30 P.M에 시작합니다.", [("time", "3:30 P.M", "15:30")]),
        ("회의는 P.M 3:30에 시작합니다.", [("time", "P.M 3:30", "15:30")]),
        ("일시: 3:30 p. m.", [("time", "3:30 p. m.", "15:30")]),
        # A spaced `시` with a particle.
        ("일시: 오후 2 시에 개최", [("time", "오후 2 시", "14:00")]),
        ("일시: 오후 2 시경", [("time", "오후 2 시", "14:00")]),
        ("PM10 시가지 측정", []),
        # `PM10`, `PM2.5` and `AM/PM` are no morning or afternoon word.
        ("PM10 농도 측정, 9:00 시작", [("time", "9:00", "09:00")]),
        ("PM2.5 측정, 9:00 시작", [("time", "9:00", "09:00")]),
        ("AM/PM 표기 금지, 9:00 시작", [("time", "9:00", "09:00")]),
        # A single number after a date is no counted list.
        ("일시: 2026. 12. 10, 2차 협의회", [("date", "2026. 12. 10", "2026. 12. 10.")]),
        ("회의: 2026. 12. 10, 2회의실", [("date", "2026. 12. 10", "2026. 12. 10.")]),
        ("참석: 2026. 12. 10, 3기관 합동 점검", [("date", "2026. 12. 10", "2026. 12. 10.")]),
        ("일시: 2026. 12, 1차 회의", [("date", "2026. 12", "2026. 12.")]),
        ("대상: 2026. 1, 2회차 협의", []),
        ("대상: 2026. 2·3차년도 사업", []),
        ("대상: 2026. 2, 3년차 점검", []),
        # A spelled date before a number of days; a range of days is not read.
        (
            "교육: 2026년 3월 2일 3일간, 접수: 2026. 2. 1.",
            [("date", "2026년 3월 2일", "2026. 3. 2.")],
        ),
        ("기간: 2026년 12월 1~10일, 접수: 2026. 11. 1.", []),
        # A spaced tilde after a date the date rule reads, or a month and day.
        (
            "기간: 2026.3.2 ~ 2026.12.31",
            [
                ("date", "2026.3.2", "2026. 3. 2."),
                ("range", " ~ ", "~"),
                ("date", "2026.12.31", "2026. 12. 31."),
            ],
        ),
        ("기간: 3. 2.(월) ~ 3. 6.(금)", [("range", " ~ ", "~")]),
        ("목표: 1. ~ 3. 항목 참조", []),
        ("버전 3.2. ~ 4.1. 변경", []),
        # A reading is a word of its own; a note is no reading.
        (
            "포상금: 상품권 금 50,000원(오만원권 1매)",
            [("amount", "금 50,000원", "금50,000원(금오만원)")],
        ),
        (
            "참가비: 금 5,000원(이천원 인상분 포함)",
            [("amount", "금 5,000원", "금5,000원(금오천원)")],
        ),
        ("참가비: 금 5,000원(금오천원 부가세 포함)", []),
        # A reading that cannot be told differs.
        (
            "집행액: 금50,000원(금오오천원)",
            [("amount", "금50,000원(금오오천원)", "금50,000원(금오만원)")],
        ),
        # Several 십/백/천 in one group.
        (
            "사업비: 금 1억 2천 5백만원",
            [("amount", "금 1억 2천 5백만원", "금1억2천5백만원(금일억이천오백만원)")],
        ),
        ("집행액: 금2천5백원", [("amount", "금2천5백원", "금2천5백원(금이천오백원)")]),
        ("집행액: 금 2천 500만원", [("amount", "금 2천 500만원", "금2천500만원(금이천오백만원)")]),
        ("집행액: 금 1억 5천3백만원(금일억오천삼백만원)", []),
        ("집행액: 금 2천 5,000원", [("amount", "금 2천 5,000원", None)]),
        # Digits of another width are read as digits.
        ("시행일: ２０２６.３.２.", [("date", "２０２６.３.２.", "2026. 3. 2.")]),
        ("시행일: 20２６.３.２.", [("date", "20２６.３.２.", "2026. 3. 2.")]),
        ("회의는 ９:３０에 시작한다.", [("time", "９:３０", "09:30")]),
        # Fourth review: a counted list before the copula or 분/별/용 is no date.
        ("대상 기간은 2026. 3·4분기이며, 제출 기한은 2026. 12. 31.입니다.", []),
        ("대상 사업은 2026. 2·3차년도인 경우에 한하며 2026년 12월 10일까지 신청합니다.", []),
        ("가나다물산 주식회사의 2026. 1·2분기분 이자를 지급합니다.", []),
        ("라마바은행은 2026. 3·4분기별 실적을 제출합니다.", []),
        ("교육비: 2026. 1·2학기용 교재", []),
        # Fine dust is no afternoon (`PM10 시도`); `PM 3시`, `PM3시` and `PM10:30` are.
        (
            "측정 결과 PM10 시도 평균은 45㎍/㎥이며, 측정은 9:00에 합니다.",
            [("time", "9:00", "09:00")],
        ),
        ("회의: PM3시", [("time", "PM3시", "15:00")]),
        ("회의: PM10:30", [("time", "PM10:30", "22:30")]),
        # Full-width marks typed in the IME's full-width mode.
        ("시행일: ２０２６．３．２．", [("date", "２０２６．３．２．", "2026. 3. 2.")]),
        ("시간: 오후 ３：３０", [("time", "오후 ３：３０", "15:30")]),
        ("참가비: 금 ５，０００원", [("amount", "금 ５，０００원", "금5,000원(금오천원)")]),
        ("참가비: 금 5,000원（금오천원）", []),
        # Direction marks Word shows as nothing.
        ("시행일: 2026.\u202a3.\u202c2.", [("date", "2026.3.2.", "2026. 3. 2.")]),
        ("시간: 오후\u2066 3시\u2069", [("time", "오후 3시", "15:00")]),
    ],
)
def test_notation_of_one_paragraph(line: str, findings: list) -> None:
    assert listed(office_notation(document_of(line))) == findings


def test_characters_word_shows_as_nothing_are_not_read(tmp_path: Path) -> None:
    space = "\u200b"
    body = (
        f"시행일: 2026.{space}3.{space}2.\n\n금\u2060{space}1,000원을 지급한다.\n\n"
        f"오후{space}3시에 시작한다.\n\n기간: 2026. 3. 2.{space}~{space}12. 31.\n"
    )
    assert notation(tmp_path / "letter", body) == [
        ("date", "2026.3.2.", "2026. 3. 2."),
        ("amount", "금1,000원", "금1,000원(금일천원)"),
        ("time", "오후3시", "15:00"),
    ]
    reuse = "가나다물산 주식회사(이하 “회사”)는 체결한다.\n\n가나다물산\ufeff주식회사는 보고한다.\n"
    assert reused(tmp_path / "plain", reuse) == [("가나다물산 주식회사", "회사")]


def test_code_is_not_read_for_notation(tmp_path: Path) -> None:
    body = "형식 예: `2026.3.2.`, `오후 3시`, `금5,000원`\n"
    assert notation(tmp_path, body) == []


# ═══════════════════════════════════════════════════════════════════════════════
# DEFINED SHORT NAMES (H4)
# ═══════════════════════════════════════════════════════════════════════════════


def test_the_review_document_lists_both_reuses_and_stays_ok(tmp_path: Path) -> None:
    result = render(tmp_path, REVIEW_H4)
    assert result["ok"] and result["status"] == "ready_for_review"
    assert result["abbreviation_reuse"] == [
        {
            "name": "가나다물산 주식회사",
            "short": "회사",
            "heading": None,
            "context": "가나다물산 주식회사는 매 분기 말 집금 현황을 라마바은행 신탁부에 통지한…",
        },
        {
            "name": "라마바은행 신탁부",
            "short": "수탁자",
            "heading": None,
            "context": (
                "가나다물산 주식회사는 매 분기 말 집금 현황을 라마바은행 신탁부에 통지한다."
            ),
        },
    ]
    assert result["office_notation"] == [] and result["audit"]["warnings"] == []


def test_a_reuse_names_its_heading(tmp_path: Path) -> None:
    result = render(
        tmp_path,
        "---\nprofile: plain\n---\n가나다물산 주식회사(이하 “회사”)는 신탁한다.\n\n"
        "## 통지\n\n가나다물산 주식회사는 통지한다.\n",
    )
    assert [(item["name"], item["heading"]) for item in result["abbreviation_reuse"]] == [
        ("가나다물산 주식회사", "통지")
    ]


def test_a_name_written_alone_is_not_listed(tmp_path: Path) -> None:
    body = (
        "가나다물산 주식회사(이하 “회사”)는 신탁한다.\n\n"
        "| 당사자 | 역할 |\n|---|---|\n| 가나다물산 주식회사 | 위탁자 |\n\n"
        "예금주: 가나다물산 주식회사; 계좌번호: 000-0000\n\n"
        "당사자: 가나다물산 주식회사 및 라마바은행 신탁부\n"
    )
    assert reused(tmp_path, body) == []


@pytest.mark.xfail(
    strict=True,
    reason="limit: a long name followed by a space and a conjunction is not listed "
    "(docs/verification-content-checks-20261209.md §5)",
)
def test_a_long_name_before_a_conjunction_is_missed(tmp_path: Path) -> None:
    body = (
        "가나다물산 주식회사(이하 “회사”)와 라마바은행 신탁부(이하 “수탁자”)는 체결한다.\n\n"
        "가나다물산 주식회사 및 수탁자는 다음 의무를 진다.\n"
    )
    assert reused(tmp_path, body) == [("가나다물산 주식회사", "회사")]


def test_reuse_counts_only_after_the_defining_sentence(tmp_path: Path) -> None:
    body = (
        "가나다물산 주식회사는 먼저 적는다.\n\n"
        "가나다물산 주식회사(이하 “회사”)는 가나다물산 주식회사의 자산을 신탁한다. "
        "가나다물산 주식회사가 통지한다.\n\n"
        "신가나다물산 주식회사는 다른 회사다.\n"
    )
    assert reused(tmp_path, body) == [("가나다물산 주식회사", "회사")]


def test_a_date_does_not_end_the_defining_sentence(tmp_path: Path) -> None:
    body = "가나다물산 주식회사(이하 “회사”)는 2026. 3. 2. 가나다물산 주식회사의 자산을 신탁한다.\n"
    assert reused(tmp_path, body) == []


@pytest.mark.parametrize(
    "definition",
    [
        '(이하 "회사"라 한다)',
        "(이하 ‘회사’)",
        "(이하 「회사」)",
        "(이하, “회사”라고 함)",
        "(이하 본 계약에서 “회사”라 한다)",
        "(이하 “회사”라 한다.)",
        "(이하 “회사”라 합니다)",
        "(이하 “회사”로 한다)",
        "(이하 “회사”라 약칭한다)",
        "(서울특별시 소재, 이하 “회사”)",
    ],
)
def test_each_way_of_defining_gives_a_short_name(tmp_path: Path, definition: str) -> None:
    body = f"가나다물산 주식회사{definition}는 신탁한다.\n\n가나다물산 주식회사는 통지한다.\n"
    assert reused(tmp_path, body) == [("가나다물산 주식회사", "회사")]


def test_the_first_of_several_short_names_is_given(tmp_path: Path) -> None:
    body = (
        "가나다물산 주식회사(이하 “회사” 또는 “갑”)는 신탁한다.\n\n"
        "가나다물산 주식회사(이하 “을”)는 다시 정한다.\n\n가나다물산 주식회사는 통지한다.\n"
    )
    assert reused(tmp_path, body) == [("가나다물산 주식회사", "회사")]


def test_how_far_back_a_long_name_reaches(tmp_path: Path) -> None:
    body = (
        "법에 따라 설립된 가나다제일차 유한회사(이하 “SPC”)는 발행한다.\n\n"
        "가나다물산 주식회사(이하 “갑”)와 라마바은행(이하 “을”)은 체결한다.\n\n"
        "• 가나다제일차(유)(이하 “차주”)가 차입한다.\n\n"
        "ABC Capital Co., Ltd.(이하 “ABC”)는 주선한다.\n\n"
        "가나다제일차 유한회사가 발행하고 라마바은행은 대출하며 "
        "가나다제일차(유)는 상환하고 ABC Capital Co., Ltd.는 보고한다.\n"
    )
    assert reused(tmp_path, body) == [
        ("가나다제일차 유한회사", "SPC"),
        ("라마바은행", "을"),
        ("가나다제일차(유)", "차주"),
        ("ABC Capital Co., Ltd.", "ABC"),
    ]


@pytest.mark.parametrize(
    ("body", "findings"),
    [
        # Quotation marks or 「」 delimit the name, whatever it holds.
        (
            "회사는 「자산유동화에 관한 법률」(이하 “자산유동화법”)에 따라 등록한다.\n\n"
            "회사는 자산유동화에 관한 법률에 따라 보고하고 「자산유동화에 관한 법률」에 따른다.\n",
            [("자산유동화에 관한 법률", "자산유동화법")] * 2,
        ),
        (
            "회사는 “가나다 타워 신축사업”(이하 “본건 사업”)을 추진한다.\n\n"
            "가나다 타워 신축사업은 준공한다.\n",
            [("가나다 타워 신축사업", "본건 사업")],
        ),
        (
            "“라마바은행”(이하 “은행”)과 체결한다.\n\n라마바은행은 검토한다.\n",
            [("라마바은행", "은행")],
        ),
        # A closing mark without its opening mark gives no name.
        ("가나다물산 주식회사”(이하 “회사”)는 신탁한다.\n\n가나다물산 주식회사는 통지한다.\n", []),
        # Six words are read, seven are not.
        (
            "알파 베타 감마 델타 엡실론 제타(이하 “여섯”)를 본다.\n\n"
            "알파 베타 감마 델타 엡실론 제타를 다시 본다.\n",
            [("알파 베타 감마 델타 엡실론 제타", "여섯")],
        ),
        (
            "알파 베타 감마 델타 엡실론 제타 에타(이하 “일곱”)를 본다.\n\n"
            "알파 베타 감마 델타 엡실론 제타 에타를 다시 본다.\n",
            [],
        ),
        # A colon, an article title and the particle after a definition start it.
        (
            "차주: 가나다물산 주식회사(이하 “회사”)\n\n가나다물산 주식회사는 통지한다.\n",
            [("가나다물산 주식회사", "회사")],
        ),
        (
            "제2조(차주) 가나다물산 주식회사(이하 “차주”)는 차입한다.\n\n"
            "제3조(사용) 가나다물산 주식회사는 사용한다.\n",
            [("가나다물산 주식회사", "차주")],
        ),
        (
            "가나다물산 주식회사(이하 “갑”) 및 라마바은행(이하 “을”)은 체결한다.\n\n라마바은행은 대출한다.\n",
            [("라마바은행", "을")],
        ),
        (
            "가나다물산 주식회사(이하 “병”)는 라마바증권(이하 “정”)에 위탁한다.\n\n라마바증권은 보고한다.\n",
            [("라마바증권", "정")],
        ),
        # A word with its own parenthesis, and a Latin one in parentheses.
        (
            "가나다물산(주) 서울지점(이하 “지점”)이 접수한다.\n\n가나다물산(주) 서울지점은 통지한다.\n",
            [("가나다물산(주) 서울지점", "지점")],
        ),
        (
            "라마바 Capital (Singapore) Pte. Ltd.(이하 “SPC”)는 인수한다.\n\n"
            "마바사 Investment Pte. Ltd.는 보유하고 라마바 Capital (Singapore) Pte. Ltd.는 "
            "상환한다.\n",
            [("라마바 Capital (Singapore) Pte. Ltd.", "SPC")],
        ),
        (
            "가나다 Holdings (Hong Kong) Limited(이하 “보증인”)는 보증한다.\n\n"
            "가나다 Holdings (Hong Kong) Limited는 보증료를 받는다.\n",
            [("가나다 Holdings (Hong Kong) Limited", "보증인")],
        ),
        # A footnote mark is not part of the name, whichever reference it is.
        (
            "가나다물산 주식회사[^1](이하 “회사”)는 차입한다.\n\n가나다물산 주식회사는 사용한다.\n\n"
            "[^1]: 가상의 회사이다.\n",
            [("가나다물산 주식회사", "회사")],
        ),
        (
            "본건은 물류센터 사업이다[^1].\n\n가나다개발 주식회사[^1](이하 “시행사”)는 매입한다.\n\n"
            "가나다개발 주식회사는 착공한다.\n\n[^1]: 가상의 사업과 회사이다.\n",
            [("가나다개발 주식회사", "시행사")],
        ),
        # A party's role, a sentence adverb and a quoted term before the name.
        (
            "위탁자 가나다개발 주식회사(이하 “위탁자”)와 수탁자 라마바은행 신탁부(이하 “수탁자”)는 "
            "체결한다.\n\n가나다개발 주식회사는 라마바은행 신탁부에 신탁한다.\n",
            [("가나다개발 주식회사", "위탁자"), ("라마바은행 신탁부", "수탁자")],
        ),
        (
            "한편 라마바자산관리 주식회사(이하 “자산관리자”)는 임대 업무를 맡는다. "
            "라마바자산관리 주식회사는 보고한다.\n",
            [("라마바자산관리 주식회사", "자산관리자")],
        ),
        (
            "1. “시공사”란 다라마건설 주식회사(이하 “다라마건설”)를 말한다.\n\n"
            "다라마건설 주식회사는 신축한다.\n",
            [("다라마건설 주식회사", "다라마건설")],
        ),
        # A one-word name after a particle or `즉` names an organisation.
        (
            "회사는 라마바증권(이하 “주선인”)에 위탁한다.\n\n라마바증권은 보고한다.\n",
            [("라마바증권", "주선인")],
        ),
        (
            "대주, 즉 라마바은행(이하 “대주”)은 대출한다.\n\n라마바은행은 확인한다.\n",
            [("라마바은행", "대주")],
        ),
        # A comma that ends a clause, not a list.
        (
            "이에, 가나다물산 주식회사(이하 “회사”)는 차입한다.\n\n가나다물산 주식회사는 상환한다.\n",
            [("가나다물산 주식회사", "회사")],
        ),
    ],
)
def test_which_long_name_is_read(tmp_path: Path, body: str, findings: list) -> None:
    assert reused(tmp_path, body) == findings


@pytest.mark.parametrize(
    "body",
    [
        "다음 각 호의 금액(이하 “비용”)을 지급한다.\n\n금액을 지급한다.\n",
        "신탁계약(이하 “본건 신탁계약”)을 맺는다.\n\n본건 신탁계약에 따른다.\n",
        "가나다 기준(이하 같다)을 따른다.\n\n가나다 기준을 본다.\n",
        # Words outside the closed list after the quoted name define nothing.
        "담보 목록(이하 “담보”와 같다)을 본다.\n\n담보 목록을 본다.\n",
        "대출 조건(이하 “대출” 참조)을 본다.\n\n대출 조건을 본다.\n",
        "고정 금리(연 5% 이하, “고정금리”)를 본다.\n\n고정 금리를 본다.\n",
        # A conjunction joins the name to another item.
        "가나다물산 주식회사 및 가나다홀딩스 주식회사(이하 “차주들”)는 차입한다.\n\n"
        "가나다홀딩스 주식회사는 담보를 제공하지 않는다.\n",
        "회사는 원금 및 약정 이자(이하 “원리금”)를 지급한다.\n\n약정 이자는 계산한다.\n",
        # `관한` belongs to a longer name.
        "본건에는 자본시장과 금융투자업에 관한 법률 시행령(이하 “자본시장법 시행령”)이 적용된다.\n\n"
        "자산유동화에 관한 법률 시행령에 따른다.\n",
        # The genitive after a definition does not start a one-word name.
        "가나다물산 주식회사(이하 “차주”)의 대표이사(이하 “연대보증인”)는 보증한다.\n\n"
        "대주의 대표이사가 날인한다.\n",
        # A date, amount or period is no name.
        "대출 실행일을 2026. 12. 10.(이하 “인출일”)로 정한다.\n\n이자는 2027. 3. 10.에 지급한다.\n",
        "이자는 매 3개월(이하 “이자기간”)마다 지급하고 한도는 금 50억원(이하 “대출한도”)으로 한다.\n\n"
        "매 3개월마다 보고하고 금 50억원을 넘지 않는다.\n",
        # A legal form alone is no name.
        "○○○ 주식회사(이하 “회사”)는 체결한다.\n\n라마바캐피탈 주식회사가 보증한다.\n",
        "| 구분 | 명칭 |\n|---|---|\n| 매도인 | 가나다물산<br>주식회사(이하 “매도인”) |\n\n"
        "라마바캐피탈 주식회사가 보증한다.\n",
        # A name that holds `이하` is not read.
        "5억원 이하 대출(이하 “소액대출”)을 취급한다.\n\n5억원 이하 대출을 다시 본다.\n",
        "일 삼 사 오 육 칠 팔(이하 “긴 이름”)이다.\n\n일 삼 사 오 육 칠 팔을 적는다.\n",
        # Items joined by 와/과, a slash conjunction or a list comma, and a
        # short name for several items together.
        "가나다물산 주식회사와 가나다홀딩스 주식회사(이하 총칭하여 “차주”라 한다)는 약정한다.\n\n"
        "가나다홀딩스 주식회사는 담보를 제공하지 않는다.\n",
        "마바사건설 주식회사, 다라마건설 주식회사(이하 개별적으로 또는 총칭하여 “시공사”)는 "
        "부담한다.\n\n다라마건설 주식회사는 신용보강을 제공하지 않는다.\n",
        "가나다물산 주식회사 및/또는 그 계열회사(이하 “차주그룹”)는 담보를 제공하지 않는다.\n\n"
        "라마바은행 및 그 계열회사는 이 약정의 당사자가 아니다. 그 계열회사는 참여한다.\n",
        "차주는 원금과 약정 이자(이하 “원리금”)를 지급한다.\n\n약정 이자는 계산한다.\n",
        # After another definition, a common noun or a phrase that continues it.
        "가나다개발 주식회사(이하 “위탁자”)는 토지(이하 “신탁부동산”)를 신탁한다.\n\n"
        "인접한 토지는 신탁부동산에 포함되지 않는다.\n",
        "라마바은행(이하 “대주”) 및 그 계열회사(이하 “대주 계열회사”)는 거래하지 않는다.\n\n"
        "마바사증권 및 그 계열회사는 참여한다.\n",
        "본건 신탁은 마바사개발 주식회사(이하 “공동위탁자”) 소유 토지(이하 “추가 신탁토지”)도 "
        "포함한다.\n\n가나다건설 주식회사 소유 토지는 포함되지 않는다.\n",
        "분양대금은 다라마자산신탁 주식회사(이하 “신탁사”) 예금계좌(이하 “분양수입금 계좌”)로 "
        "입금된다.\n\n계약금은 수분양자 명의의 예금계좌로 반환하지 않는다.\n",
        # A connective verb form before a common noun.
        "대주는 본 약정에 따라 대출금(이하 “본건 대출금”)을 대여한다.\n\n"
        "차주는 본 약정에 따라 대출금을 상환한다.\n",
        "차주는 증설을 위하여 기계설비(이하 “본건 설비”)를 취득한다.\n\n"
        "차주는 증설을 위하여 기계설비를 추가로 취득한다.\n",
        # A date with its weekday, and amounts with a currency.
        "대출 실행일을 2026. 12. 10.(목)(이하 “인출일”)로 정한다.\n\n"
        "첫 이자는 2027. 6. 10.(목)에 지급한다.\n",
        "대출한도는 USD 50,000,000(이하 “대출한도”)으로 하고 총사업비는 "
        "KRW 120,000,000,000(이하 “총사업비”)이다.\n\n"
        "후순위 대출은 USD 50,000,000을 한도로 하고 KRW 120,000,000,000에서 차감한다.\n",
        "한도는 US$ 50,000,000(이하 “한도”)이고 상한은 50,000,000달러(이하 “상한”)이다.\n\n"
        "US$ 50,000,000을 넘고 50,000,000달러를 넘는다.\n",
        # H1's placeholder.
        "○○건설(이하 “시공사”)은 준공 의무를 부담한다.\n\n본건 건물의 건설이 지연된다.\n",
        # A short name equal to the long name without its spaces.
        "가나다 자산운용(이하 “가나다자산운용”)이 펀드를 설정한다.\n\n"
        "가나다자산운용은 보고서를 제공한다.\n",
        # A relational noun first.
        "본건 사업은 경기도 소재 토지(이하 “사업부지”)에 신축한다.\n\n"
        "충청남도 소재 토지는 사업부지에 포함되지 않는다.\n",
    ],
)
def test_what_defines_no_short_name(tmp_path: Path, body: str) -> None:
    assert reused(tmp_path, body) == []


@pytest.mark.parametrize(
    ("body", "findings"),
    [
        # Any spaces or none between the name's words.
        (
            "가나다물산 주식회사(이하 “회사”)는 신탁한다.\n\n가나다물산주식회사는 통지한다.\n",
            [("가나다물산 주식회사", "회사")],
        ),
        # A compound is another word; a run of particles is a reuse.
        (
            "대출약정(이하 “본 약정”)을 체결한다.\n\n대출약정금액은 50억원이다. 대출약정서에 정한다.\n",
            [],
        ),
        (
            "라마바은행(이하 “대주”)이 대출한다.\n\n"
            "라마바은행캐피탈은 참여하지 않는다. 라마바은행에서도 확인한다.\n",
            [("라마바은행", "대주")],
        ),
        # Spaces added to a name defined without them.
        (
            "가나다물산주식회사(이하 “회사”)는 신탁한다.\n\n가나다물산 주식회사는 통지한다.\n",
            [("가나다물산주식회사", "회사")],
        ),
        # The copula `인` takes no ending; `임` takes a particle.
        (
            "사업시행계획(이하 “사업계획”)을 수립하였다. 신탁재산(이하 “본건 재산”)을 관리한다.\n\n"
            "관리처분계획은 사업시행계획인가 후 수립한다. 신탁재산인도 절차를 진행한다.\n\n"
            "신탁재산임을 확인한다. 사업시행계획인 경우에 한한다.\n",
            [("신탁재산", "본건 재산"), ("사업시행계획", "사업계획")],
        ),
    ],
)
def test_what_counts_as_a_reuse(tmp_path: Path, body: str, findings: list) -> None:
    assert reused(tmp_path, body) == findings


@pytest.mark.parametrize(
    ("paragraphs", "findings"),
    [
        # A comma that ends a clause is no list comma.
        (
            ["이에 따라, 라마바은행(이하 “대주”)은 대출금을 지급한다.", "라마바은행은 확인한다."],
            [("라마바은행", "대주")],
        ),
        (
            ["단, 라마바은행(이하 “대주”)이 동의하면 그러하지 아니하다.", "라마바은행은 확인한다."],
            [("라마바은행", "대주")],
        ),
        (
            [
                "이 경우, 가나다홀딩스 주식회사(이하 “자금보충인”)는 보충한다.",
                "가나다홀딩스 주식회사는 확인한다.",
            ],
            [("가나다홀딩스 주식회사", "자금보충인")],
        ),
        (
            [
                "대주는 대출금을 지급하고, 라마바자산신탁 주식회사(이하 “수탁자”)는 관리한다.",
                "라마바자산신탁 주식회사는 확인한다.",
            ],
            [("라마바자산신탁 주식회사", "수탁자")],
        ),
        # After a clause comma, as after a particle, one word must name an organisation.
        (
            [
                "차주는 대출약정서, 담보신탁계약서, 자금보충약정서(이하 “금융계약서”)를 체결한다.",
                "가나다홀딩스 주식회사는 자금보충약정서에 따라 보충한다.",
            ],
            [],
        ),
        # A role before one word that names no organisation is part of the name.
        (
            [
                "본건 대출에 대하여 시행사 대표이사(이하 “연대보증인”)는 연대보증한다.",
                "시공사 대표이사는 보증하지 않는다. 대주의 대표이사가 날인한다.",
                "시행사 대표이사는 통지한다.",
            ],
            [("시행사 대표이사", "연대보증인")],
        ),
        # `○○` before the name does not hide it.
        (
            [
                "본 약정은 2026. ○○. ○○. 라마바은행(이하 “대주”)과 가나다개발 주식회사(이하 “차주”) 사이에 체결된다.",
                "라마바은행은 대출금을 지급한다.",
            ],
            [("라마바은행", "대주")],
        ),
        # An amount with its reading is a value.
        (
            [
                "대출한도: 금5,000,000,000원(금오십억원)(이하 “대출약정금”)",
                "차주는 금5,000,000,000원(금오십억원)을 한도로 인출한다.",
            ],
            [],
        ),
        (
            [
                "대출한도: USD 50,000,000(미화 오천만달러)(이하 “대출약정금”)",
                "차주는 USD 50,000,000(미화 오천만달러)을 한도로 인출한다.",
            ],
            [],
        ),
        # Text before `이하` with parentheses of its own.
        (
            [
                "가나다개발 주식회사(주소: 서울특별시 중구 가나다로 10(라마동), 이하 “위탁자”)는 신탁한다.",
                "가나다개발 주식회사는 통지한다.",
            ],
            [("가나다개발 주식회사", "위탁자")],
        ),
        # A quoted phrase before the words makes them part of a longer name.
        (
            [
                "회사는 “가나다 타워” 신축사업(이하 “본건 사업”)을 추진한다.",
                "인근 물류센터 신축사업은 본건과 무관하다.",
            ],
            [],
        ),
        # A common noun that ends like an organisation is none.
        (
            [
                "위탁자는 교부받은 수익증권(이하 “담보증권”)을 담보로 제공한다.",
                "시공사가 보유한 수익증권은 담보에 포함되지 않는다.",
            ],
            [],
        ),
        # A note in parentheses after the name leaves an unclosed name: none.
        (
            [
                "가나다개발 주식회사(대표이사: 가나다)(이하 “차주”)는 차입한다.",
                "가나다)은 통지한다.",
            ],
            [],
        ),
        # A date before the name ends the phrase before it, as a particle does.
        (
            [
                "본 약정은 2026년 12월 10일 라마바은행(이하 “대주”)과 체결된다.",
                "라마바은행은 대출금을 지급한다.",
            ],
            [("라마바은행", "대주")],
        ),
        (["2026년 12월 10일 대출금(이하 “본건 대출”)을 지급한다.", "대출금은 상환한다."], []),
        # The period of a Latin legal form does not end the defining sentence.
        (
            [
                "가나다물산 주식회사(이하 “회사”)는 ABC Capital Co., Ltd. 및 라마바은행과 함께 "
                "가나다물산 주식회사의 자산을 신탁한다."
            ],
            [],
        ),
        # The copula with its endings after a reuse.
        (
            [
                "가나다물산 주식회사(이하 “갑”)라 한다.",
                "상대방은 가나다물산 주식회사이오니 참고한다.",
            ],
            [("가나다물산 주식회사", "갑")],
        ),
        # A name of more than 60 characters is none; one of 60 is read.
        (["가" * 61 + "(이하 “회사”)는 체결한다.", "가" * 61 + "는 한다."], []),
        (["가" * 60 + "(이하 “회사”)는 체결한다.", "가" * 60 + "는 한다."], [("가" * 60, "회사")]),
        # Up to three spaces between two characters of a reuse.
        (
            ["가나다물산 주식회사(이하 “회사”)는 체결한다.", "가나다물산   주식회사는 보고한다."],
            [("가나다물산 주식회사", "회사")],
        ),
        # Fourth review: a duration or a lone year is part of the name, and so
        # is the date of a dated document; only the end of a date stops.
        (
            [
                "대주는 90일 이상 연체채권(이하 “부실채권”)을 매각할 수 있다.",
                "30일 이상 연체채권은 별도로 관리한다.",
            ],
            [],
        ),
        (
            [
                "회사는 3년 만기 무보증 회사채(이하 “본건 사채”)를 발행한다.",
                "5년 만기 무보증 회사채는 발행하지 않는다.",
            ],
            [],
        ),
        (
            [
                "회사는 2026년 제1회 무보증사채(이하 “본건 사채”)를 발행한다.",
                "2027년 제1회 무보증사채는 별도다.",
            ],
            [],
        ),
        (
            [
                "차주와 대주가 체결한 2026년 12월 10일자 대출약정서(이하 “본 약정”)에 따른다.",
                "2027년 1월 5일자 대출약정서는 무관하다.",
                "차주는 2026년 12월 10일자 대출약정서에 따라 인출한다.",
            ],
            [("2026년 12월 10일자 대출약정서", "본 약정")],
        ),
        # A role ends the reading back whatever stands before it.
        (
            [
                "위탁자 겸 수익자 가나다개발 주식회사(이하 “위탁자”)는 신탁한다.",
                "가나다개발 주식회사는 통지한다.",
            ],
            [("가나다개발 주식회사", "위탁자")],
        ),
        (
            [
                "1순위 우선수익자 겸 대주 라마바은행(이하 “대주”)은 대출한다.",
                "라마바은행은 통지한다.",
            ],
            [("라마바은행", "대주")],
        ),
        # Common nouns that end like an organisation.
        (
            [
                "가나다제일차 유한회사는 유동화증권(이하 “본건 증권”)을 매각한다.",
                "다른 회사가 발행한 유동화증권은 담보에 포함되지 않는다.",
            ],
            [],
        ),
        (
            [
                "차주는 자금관리은행(이하 “관리은행”)에 계좌를 개설한다.",
                "타 사업장의 자금관리은행은 관여하지 않는다.",
            ],
            [],
        ),
        # An amount H3 reads, with 천/백 or 정, is a value.
        (
            [
                "대출한도: 금 1억 2천5백만원(이하 “대출약정금”)",
                "차주는 금 1억 2천5백만원을 인출한다.",
            ],
            [],
        ),
        (["대출한도: 금 50억원정(이하 “대출약정금”)", "차주는 금 50억원정을 인출한다."], []),
        # Latin abbreviations in any letter case do not end the sentence.
        (
            [
                "가나다물산 주식회사(이하 “회사”)는 ABC co., ltd. 및 "
                "가나다물산 주식회사의 계열회사와 거래한다."
            ],
            [],
        ),
        (
            [
                "가나다물산 주식회사(이하 “회사”)는 ABC Sdn. Bhd. 및 "
                "가나다물산 주식회사의 계열회사와 거래한다."
            ],
            [],
        ),
        # The text before `이하` is at most 80 characters, its own
        # parentheses (not nested) counted in.
        (
            [
                "가나다개발 주식회사(본점: 서울특별시 중구 가나다로 10, 가나다타워 21층"
                "(라마동 123-45, 가나다타워 21층 2101호 내지 2105호), 이하 “위탁자”)는 신탁한다.",
                "가나다개발 주식회사는 통지한다.",
            ],
            [("가나다개발 주식회사", "위탁자")],
        ),
        (
            [
                "가나다개발 주식회사(주소: " + "가" * 76 + ", 이하 “위탁자”)는 신탁한다.",
                "가나다개발 주식회사는 통지한다.",
            ],
            [("가나다개발 주식회사", "위탁자")],
        ),
        (
            [
                "가나다개발 주식회사(주소: " + "가" * 77 + ", 이하 “위탁자”)는 신탁한다.",
                "가나다개발 주식회사는 통지한다.",
            ],
            [],
        ),
        (
            [
                "가나다개발 주식회사(본점: "
                + "".join("(" + "나" * 30 + ")" for _ in range(6))
                + ", 이하 “위탁자”)는 신탁한다.",
                "가나다개발 주식회사는 통지한다.",
            ],
            [],
        ),
        # A draft's placeholder article number is an article title.
        (
            ["제○○조(대주) 라마바은행(이하 “대주”)은 대출한다.", "라마바은행은 통지한다."],
            [("라마바은행", "대주")],
        ),
    ],
)
def test_names_in_contract_sentences(paragraphs: list[str], findings: list) -> None:
    assert listed(abbreviation_reuse(document_of(*paragraphs))) == findings


@pytest.mark.xfail(
    strict=True,
    reason="limit: a name after a short name and 와/과 is not read "
    "(docs/verification-content-checks-20261209.md §5)",
)
def test_a_name_after_a_short_name_and_a_joining_particle_is_missed() -> None:
    document = document_of(
        "가나다개발 주식회사(이하 “위탁자”)는 신탁한다.",
        "위탁자와 라마바자산신탁 주식회사(이하 “수탁자”)가 체결한 신탁계약에 따른다.",
        "라마바자산신탁 주식회사는 관리한다.",
    )
    assert listed(abbreviation_reuse(document)) == [("라마바자산신탁 주식회사", "수탁자")]


def test_the_letters_own_closing_is_not_a_reuse(tmp_path: Path) -> None:
    result = render(
        tmp_path,
        "---\nprofile: office-letter\ntitle: 업무협약 체결 결과 알림\nrecipients: 내부결재\n"
        "sender:\n  organization: 가상기관\n  signatory: 가상기관장\n---\n\n"
        "1. 가상기관(이하 “기관”)과 라마바은행(이하 “은행”)은 업무협약을 체결하였습니다.\n"
        "2. 협약에 따라 기관은 은행에 사업 자료를 제공합니다.\n",
    )
    assert result["ok"] and result["abbreviation_reuse"] == []


def test_code_neither_defines_nor_reuses(tmp_path: Path) -> None:
    body = (
        "`가나다물산 주식회사(이하 “회사”)`는 예시다.\n\n"
        "라마바은행 신탁부(이하 “수탁자”)는 관리한다.\n\n"
        "가나다물산 주식회사는 적고 `라마바은행 신탁부에` 적는다.\n"
    )
    assert reused(tmp_path, body) == []


def test_a_term_value_is_read_as_shown(tmp_path: Path) -> None:
    body = (
        "---\nprofile: plain\nterms:\n  company: 가나다물산 주식회사\n---\n"
        "{{company}}(이하 “회사”)는 신탁한다.\n\n{{company}}는 통지한다.\n"
    )
    result = render(tmp_path, body)
    assert result["ok"], result["diagnostics"]
    assert [item["name"] for item in result["abbreviation_reuse"]] == ["가나다물산 주식회사"]


# ═══════════════════════════════════════════════════════════════════════════════
# THE RUNNER
# ═══════════════════════════════════════════════════════════════════════════════


def test_the_cli_prints_every_list(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    source = tmp_path / "draft.md"
    source.write_text(
        REVIEW_H3 + "\n가상기관(이하 “기관”)은 보고합니다. 가상기관은 검토합니다.\n",
        encoding="utf-8",
    )
    code = agent_render.main([str(source), "--output-dir", str(tmp_path / "render-01")])
    printed = json.loads(capsys.readouterr().out)
    assert code == 0 and listed(printed["office_notation"]) == REVIEW_H3_FINDINGS
    assert [item["name"] for item in printed["abbreviation_reuse"]] == ["가상기관"]
    saved = json.loads((tmp_path / "render-01" / "result.json").read_text(encoding="utf-8"))
    for key in ("unresolved_markers", "office_notation", "abbreviation_reuse"):
        assert saved[key] == printed[key]
    assert saved["content_check_errors"] == []


def test_a_check_that_fails_never_changes_ok(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def broken(document: object) -> list:
        raise ValueError("broken check")

    monkeypatch.setattr(content_checks, "office_notation", broken)
    result = render(tmp_path, REVIEW_H3)
    assert result["ok"] and result["status"] == "ready_for_review"
    assert result["content_check_errors"] == [
        {"check": "office_notation", "code": "ValueError", "message": "broken check"}
    ]
    assert result["office_notation"] == []
    assert result["unresolved_markers"] == [] and result["abbreviation_reuse"] == []


def test_reading_changes_nothing(tmp_path: Path) -> None:
    result = render(tmp_path, REVIEW_H3)
    path = Path(result["output"]["path"])
    before = path.read_bytes()
    document = Document(str(path))
    xml = document.element.xml
    assert listed(office_notation(document)) == REVIEW_H3_FINDINGS
    assert abbreviation_reuse(document) == []
    assert document.element.xml == xml and path.read_bytes() == before


@pytest.mark.parametrize(
    ("check", "paragraphs"),
    [
        # Definitions times paragraphs, and sentence ends found once.
        (abbreviation_reuse, ["".join(f"「가나{i}」(이하 “x{i}”) " for i in range(40000))]),
        # Names that share their first word, and a long run of words before one.
        (
            abbreviation_reuse,
            ["".join(f"가나다 회사{i}(이하 “x{i}”). " for i in range(4000)), "가나다 " * 40000],
        ),
        (abbreviation_reuse, ["A " * 300000 + "B(이하 “x”)"]),
        (
            abbreviation_reuse,
            [f"가나다물산{i} 주식회사(이하 “회사{i}”)는 체결한다." for i in range(1500)]
            + [f"문장 {i}이며 가나다물산{i} 주식회사는 보고한다." for i in range(1500)],
        ),
        # An unclosed definition with a long run of spaces does not backtrack.
        (abbreviation_reuse, ["가나다물산 주식회사(이하 “회사”" + "　" * 60000 + "끝"]),
        # One-digit hours beside many afternoon times.
        (office_notation, ["일정: " + "오후 3시 1:10 " * 16000]),
        (office_notation, ["일정: " + "오후 3시 3:30 PM " * 16000]),
        # Long runs of spaces after an amount, in a reading and after a time.
        (office_notation, ["지급액: 금1" + "　" * 100000 + "x"]),
        (office_notation, ["지급액: 금1원(" + " " * 100000 + "x"]),
        (office_notation, ["일정: 오후 3시" + "　" * 100000 + "x " + "1:10 " * 20000]),
        # A long name without quotation marks, written again letter by letter.
        (abbreviation_reuse, ["가" * 40000 + "(이하 “x”)는 체결한다.", "가 " * 40000]),
        # A name followed by a long run of spaces, read from many places.
        (abbreviation_reuse, ["가" * 60 + "(이하 “x”)는 체결한다.", "가 " * 60 + " " * 300000]),
        # Definitions with parentheses before `이하` that never close.
        (abbreviation_reuse, ["(가, (나" * 50000]),
        # Many 십/백/천 in one amount, and amounts that almost read.
        (office_notation, ["금" + "1천 " * 50000 + "원", "금 1천 2" * 40000]),
        # An unclosed bracket before many `확인 필요` is read once.
        (content_checks.unresolved_markers, ["[" + "확인 필요 " * 40000]),
    ],
)
def test_long_input_is_read_in_linear_time(check, paragraphs: list[str]) -> None:
    document = document_of(*paragraphs)
    started = time.perf_counter()
    check(document)
    assert time.perf_counter() - started < 10


def test_decomposed_hangul_is_read_as_the_syllables_word_shows() -> None:
    # Text from macOS files or PDF extraction may hold conjoining jamo; Word
    # draws them as syllables, also when a syllable is split across runs.
    def decomposed(text: str) -> str:
        return unicodedata.normalize("NFD", text)

    document = document_of(
        decomposed("가나다물산 주식회사(이하 “회사”)는 2026년 9월 25일 오후 3시에 체결합니다."),
        decomposed("가나다물산 주식회사는 금 5,000원과 [확인 필요: 기준금리]를 확인합니다."),
    )
    split = document.add_paragraph()
    split.add_run(decomposed("오")[:1])
    split.add_run(decomposed("오")[1:] + decomposed("후 4시"))
    # The 년·월·일 date is not listed: the letter writes no date in digits.
    assert listed(office_notation(document)) == [
        ("time", "오후 3시", "15:00"),
        ("amount", "금 5,000원", "금5,000원(금오천원)"),
        ("time", "오후 4시", "16:00"),
    ]
    assert listed(abbreviation_reuse(document)) == [("가나다물산 주식회사", "회사")]
    assert [found["marker"] for found in content_checks.unresolved_markers(document)] == [
        "[확인 필요: 기준금리]"
    ]


def test_a_marker_in_full_width_brackets_is_listed_as_shown() -> None:
    document = document_of("금리: ［확인 필요: 기준금리］", "발행처: ［발행처 확인］")
    assert [found["marker"] for found in content_checks.unresolved_markers(document)] == [
        "［확인 필요: 기준금리］",
        "［발행처 확인］",
    ]


def _run_with_breaks(count: int):
    """A document whose one run holds `count` pieces of text and line breaks."""
    document = Document()
    run = document.add_paragraph().add_run("2026.3.2.")
    for _ in range(count):
        run.add_break()
        run.add_text("가")
    return document


def _code_panels(count: int):
    """A document of `count` code panels as the renderer marks them."""
    document = Document()
    body = document.element.body
    panels = "".join(
        f'<w:tbl><w:tr><w:tc><w:p><w:bookmarkStart w:id="{index}" '
        f'w:name="_ibrep_CODE_BLOCK_{index}"/><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
        for index in range(count)
    )
    holder = parse_xml(
        f"<w:body {nsdecls('w')}>{panels}<w:p><w:r><w:t>2026.3.2.</w:t></w:r></w:p></w:body>"
    )
    end = body[-1]  # the section properties stay last
    for child in list(holder):
        end.addprevious(child)
    return document


@pytest.mark.parametrize(
    "check", [content_checks.unresolved_markers, office_notation, abbreviation_reuse]
)
@pytest.mark.parametrize("build", [_run_with_breaks, _code_panels])
def test_the_shown_text_is_read_in_linear_time(check, build) -> None:
    # A run's properties are read once however many children it has, and
    # each code panel is found once.
    document = build(40000)
    started = time.perf_counter()
    check(document)
    assert time.perf_counter() - started < 10


# ═══════════════════════════════════════════════════════════════════════════════
# REPOSITORY SAMPLES
# ═══════════════════════════════════════════════════════════════════════════════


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
    doc = IBDocumentRenderer(options=case.options).render(model)
    if model.parsed_profile == "office-letter":
        assert office_notation(doc) == []
    assert abbreviation_reuse(doc) == []
