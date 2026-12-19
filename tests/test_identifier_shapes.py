"""Resident and foreigner registration numbers in the runner's result (hangeul-gosu H11).

Owner decision HD7 (2026-12-10): only these numbers are listed. A document
that shows one is listed with the number masked; a corporate registration
number, an account number or a phone number is not. The list never changes
`ok` or the document.

No number that passes a check is written in this file: the public
repository must not hold one, since it could be a real person's. Each is
put together when the test runs, from a made-up date and serial.
"""

import json
import time
from pathlib import Path

import pytest
from docx import Document

from content_checks import identifier_shapes, unresolved_markers
from scripts.agent_render import render_document
from scripts.sample_corpus import PROJECT_ROOT, render_corpus

FRONT = (
    "---\nprofile: business-report\ntitle: 가상 검토\ncompany: 가나다물산\n---\n\n# 1. 당사자\n\n"
)
# The made-up number of the review: its last digit is not its check digit.
REVIEW_NUMBER = "900101-1234567"


def resident(first: str, rest: str, foreigner: bool = False) -> str:
    """Six digits and six more, with the check digit that makes them a number."""
    digits = [int(character) for character in first + rest]
    total = sum(
        digit * weight
        for digit, weight in zip(digits, (2, 3, 4, 5, 6, 7, 8, 9, 2, 3, 4, 5), strict=True)
    )
    check = (11 - total % 11) % 10
    return f"{first}-{rest}{(check + 2) % 10 if foreigner else check}"


def corporate(first: str, rest: str) -> str:
    """A corporate registration number: registry and kind, serial, check digit."""
    digits = [int(character) for character in first + rest]
    total = sum(digit * weight for digit, weight in zip(digits, (1, 2) * 6, strict=True))
    return f"{first}-{rest}{(10 - total % 10) % 10}"


def is_corporate(number: str) -> bool:
    digits = [int(character) for character in number if character.isdigit()]
    return corporate(number[:6], "".join(map(str, digits[6:12]))) == number


def not_corporate(first: str, start: str) -> str:
    """A resident number of this date and seventh digit that is no corporate number."""
    for serial in range(100_000):
        number = resident(first, f"{start}{serial:05d}")
        if not is_corporate(number):
            return number
    raise AssertionError("no such number")


def run(tmp_path: Path, body: str, name: str = "doc") -> dict:
    tmp_path.mkdir(parents=True, exist_ok=True)
    source = tmp_path / f"{name}.md"
    source.write_text(FRONT + body, encoding="utf-8")
    result = render_document(str(source), str(tmp_path / f"render-{name}"))
    assert result["ok"], result["diagnostics"]
    assert result["content_check_errors"] == []
    return result


def kinds(tmp_path: Path, body: str) -> list[tuple[str, str]]:
    return [(entry["kind"], entry["check"]) for entry in run(tmp_path, body)["identifier_shapes"]]


# ═══════════════════════════════════════════════════════════════════════════════
# WHAT IS LISTED
# ═══════════════════════════════════════════════════════════════════════════════


def test_a_resident_number_is_listed_masked_with_its_place(tmp_path: Path) -> None:
    number = not_corporate("900101", "1")
    result = run(tmp_path, f"대표이사 홍길동(주민등록번호 {number})이 서명한다.\n")
    assert result["identifier_shapes"] == [
        {
            "kind": "resident_registration",
            "masked": "90****-*******",
            "check": "valid",
            "also_corporate": False,
            "part": "body",
            "heading": "1. 당사자",
            "context": "대표이사 홍길동(주민등록번호 90****-*******)이 서명한다.",
        }
    ]
    # The number itself is nowhere in the result.
    assert number not in json.dumps(result, ensure_ascii=False)
    assert number[7:] not in json.dumps(result["identifier_shapes"], ensure_ascii=False)


@pytest.mark.parametrize(
    ("first", "start", "foreigner", "kind"),
    [
        ("900101", "1", False, "resident_registration"),
        ("851231", "2", False, "resident_registration"),
        ("050229"[:4] + "28", "3", False, "resident_registration"),
        ("000229", "4", False, "resident_registration"),  # 2000 is a leap year
        ("900101", "5", True, "foreigner_registration"),
        ("010615", "8", True, "foreigner_registration"),
    ],
)
def test_each_kind_is_read_by_its_seventh_digit_and_check(
    tmp_path: Path, first: str, start: str, foreigner: bool, kind: str
) -> None:
    number = resident(first, start + "23456", foreigner)
    assert kinds(tmp_path, f"번호는 {number}이다.\n") == [(kind, "valid")]


@pytest.mark.parametrize(
    "joined",
    [
        "{a}-{b}",
        "{a} - {b}",
        "{a}{b}",
        "{a} {b}",
        "{a}–{b}",
        "{a}‑{b}",
        "{a}－{b}",  # full-width hyphen, as full-width digits are typed
        "{a}\u00a0{b}",
        "{a}\u00a0-\u00a0{b}",
    ],
)
def test_the_two_halves_may_be_joined_in_several_ways(tmp_path: Path, joined: str) -> None:
    first, rest = resident("900101", "123456").split("-")
    text = joined.format(a=first, b=rest)
    (entry,) = run(tmp_path, f"번호 {text} 이다.\n")["identifier_shapes"]
    assert entry["masked"] == "90" + "".join("*" if c.isdigit() else c for c in text[2:])


def test_full_width_digits_are_read(tmp_path: Path) -> None:
    number = resident("900101", "123456").translate(
        str.maketrans("0123456789", "０１２３４５６７８９")
    )
    (entry,) = run(tmp_path, f"번호는 {number}이다.\n")["identifier_shapes"]
    assert entry["kind"] == "resident_registration" and entry["masked"].startswith("９０*")


def test_every_part_and_code_are_read(tmp_path: Path) -> None:
    one, two, three = (resident("900101", f"1{serial}") for serial in ("11111", "22222", "33333"))
    body = (
        f"| 구분 | 번호 |\n|---|---|\n| 대표 | {one} |\n\n"
        f"글이다.[^1] 명령은 `{two}`이다.\n\n```\n{three}\n```\n\n[^1]: 각주의 {one}.\n"
    )
    found = run(tmp_path, body)["identifier_shapes"]
    assert [entry["part"] for entry in found] == ["body", "body", "body", "footnotes"]
    assert all(entry["kind"] == "resident_registration" for entry in found)


def test_a_birth_from_october_2020_is_listed_without_a_check_digit(tmp_path: Path) -> None:
    # Those numbers have random digits: the last one is no check digit.
    valid = resident("210305", "312345")
    wrong = valid[:-1] + str((int(valid[-1]) + 1) % 10)
    if is_corporate(wrong):
        wrong = valid[:-1] + str((int(valid[-1]) + 2) % 10)
    assert kinds(tmp_path, f"자녀 {wrong}.\n") == [("resident_registration", "none")]
    # Before October 2020 the check digit decides.
    older = resident("200930", "312345")
    wrong_older = older[:-1] + str((int(older[-1]) + 1) % 10)
    if is_corporate(wrong_older):
        wrong_older = older[:-1] + str((int(older[-1]) + 2) % 10)
    assert run(tmp_path, f"자녀 {wrong_older}.\n", name="older")["identifier_shapes"] == []


# ═══════════════════════════════════════════════════════════════════════════════
# WHAT IS NOT LISTED
# ═══════════════════════════════════════════════════════════════════════════════


def test_a_corporate_registration_number_is_not_listed(tmp_path: Path) -> None:
    # Registry 1101 and kind 11 read as the date 2011-01-11 (or 1911).
    numbers = []
    for serial in range(40):
        number = corporate("110111", f"{serial:06d}"[::-1])
        serial_digits = number[7:13]
        as_resident = resident("110111", serial_digits, foreigner=serial_digits[0] in "5678")
        if as_resident != number:  # its check digit is not a resident number's
            numbers.append(number)
    assert len(numbers) >= 30
    body = "".join(
        f"가나다 제{index}호 주식회사(법인등록번호 {number})\n\n"
        for index, number in enumerate(numbers)
    )
    assert run(tmp_path, body)["identifier_shapes"] == []


def test_a_number_that_passes_both_checks_is_listed_as_also_corporate(tmp_path: Path) -> None:
    both = next(
        number
        for serial in range(100_000)
        if is_corporate(number := resident("110111", f"1{serial:05d}"))
    )
    (entry,) = run(tmp_path, f"번호는 {both}이다.\n")["identifier_shapes"]
    assert (entry["kind"], entry["check"], entry["also_corporate"]) == (
        "resident_registration",
        "valid",
        True,
    )


@pytest.mark.parametrize(
    "text",
    [
        REVIEW_NUMBER,  # the last digit is not the check digit
        "901301-1234567",  # month 13
        "900230-1234567",  # 30 February
        "010229-3234567",  # 2001 is no leap year
        "900101-9234567",  # seventh digit 9
        "900101-0234567",
        "계좌 110-123-456789",
        "계좌 1002-345-678901",
        "전화 010-1234-5678, 02-123-4567",
        "사업자등록번호 123-45-67890",
        "금액 1,234,567,890,123원",
        "2026. 12. 10.",
    ],
)
def test_other_numbers_are_not_listed(tmp_path: Path, text: str) -> None:
    assert run(tmp_path, f"{text} 이다.\n")["identifier_shapes"] == []


def test_a_number_inside_a_longer_number_is_not_listed(tmp_path: Path) -> None:
    number = resident("900101", "123456")
    body = f"일련번호 1{number.replace('-', '')}9, 또 {number}0, 또 12-{number}-3 이다.\n"
    assert run(tmp_path, body)["identifier_shapes"] == []


# ═══════════════════════════════════════════════════════════════════════════════
# THE RUNNER
# ═══════════════════════════════════════════════════════════════════════════════


def test_the_list_never_changes_ok_or_the_document(tmp_path: Path) -> None:
    number = resident("900101", "123456")
    listed = run(tmp_path, f"번호는 {number}이다.\n", name="listed")
    assert len(listed["identifier_shapes"]) == 1
    assert (listed["ok"], listed["status"], listed["diagnostics"]) == (True, "ready_for_review", [])
    # The document is written as given: the list is a report, not a filter.
    document = Document(listed["output"]["path"])
    assert any(number in paragraph.text for paragraph in document.paragraphs)
    assert run(tmp_path, "번호가 없다.\n", name="clean")["identifier_shapes"] == []


def test_a_header_number_is_listed_once(tmp_path: Path) -> None:
    number = resident("900101", "123456")
    front = f"---\nprofile: business-report\ntitle: 가상 검토\ncompany: 가나다 {number}\n---\n\n"
    source = tmp_path / "doc.md"
    source.write_text(
        front + "# 1. 장\n\n글이다.\n\n## ---\n\n# 2. 장\n\n글이다.\n", encoding="utf-8"
    )
    result = render_document(str(source), str(tmp_path / "render"))
    assert [entry["part"] for entry in result["identifier_shapes"]] == ["header"]


def test_no_repository_sample_is_listed(tmp_path: Path) -> None:
    for path in render_corpus(tmp_path / "corpus", PROJECT_ROOT):
        assert identifier_shapes(Document(str(path))) == [], path.name


# ═══════════════════════════════════════════════════════════════════════════════
# THE OTHER LISTS OF THE RESULT (2026-12-10)
# ═══════════════════════════════════════════════════════════════════════════════


def quoted(tmp_path: Path, body: str, front: str = FRONT, **options: str) -> dict:
    """The runner's result for a document, with any option files written beside it."""
    tmp_path.mkdir(parents=True, exist_ok=True)
    source = tmp_path / "doc.md"
    source.write_text(front + body, encoding="utf-8")
    paths = {}
    for key, text in options.items():
        if key == "previous_docx":
            paths[key] = text
            continue
        file = tmp_path / (key + (".json" if key == "document_checks" else ".txt"))
        file.write_text(text, encoding="utf-8")
        paths[key] = str(file)
    result = render_document(str(source), str(tmp_path / "render"), **paths)
    assert result["ok"], result["diagnostics"]
    assert result["content_check_errors"] == []
    # What the runner returns is what it wrote.
    written = json.loads(Path(result["output"]["path"]).with_name("result.json").read_text("utf-8"))
    assert written == json.loads(json.dumps(result, ensure_ascii=False))
    return result


def nowhere(result: dict, number: str) -> None:
    text = json.dumps(result, ensure_ascii=False)
    assert number not in text
    assert number.replace("-", "") not in text
    assert number[7:] not in text  # the seven digits that tell the person


def test_a_marker_beside_a_number_does_not_repeat_it(tmp_path: Path) -> None:
    number = not_corporate("900101", "1")
    result = quoted(tmp_path, f"대표자 번호는 {number}이다 [확인 필요: 삭제 여부].\n")
    (marker,) = result["unresolved_markers"]
    assert "90****-*******" in marker["context"]
    assert len(result["identifier_shapes"]) == 1
    nowhere(result, number)


def test_a_marker_beside_a_full_width_joined_number_does_not_repeat_it(tmp_path: Path) -> None:
    number = not_corporate("900101", "1").replace("-", "－")
    result = quoted(tmp_path, f"대표자 번호는 {number}이다 [확인 필요: 삭제 여부].\n")
    (marker,) = result["unresolved_markers"]
    assert "90****－*******" in marker["context"]
    assert number[7:] not in json.dumps(result, ensure_ascii=False)


def test_a_changed_paragraph_does_not_repeat_its_number(tmp_path: Path) -> None:
    number = not_corporate("900101", "1")
    old = quoted(tmp_path / "old", f"대표자 번호는 {number}이다. 주소는 가상이다.\n")
    new = quoted(
        tmp_path / "new",
        f"대표자 번호는 {number}이다. 주소는 가상으로 적었다.\n",
        previous_docx=old["output"]["path"],
    )
    (change,) = new["text_changes"]["changes"]
    assert "90****-*******" in change["before"][0] and "90****-*******" in change["after"][0]
    assert (change["changed_from"], change["changed_to"]) == ("이", "으로 적었")
    assert new["text_changes"]["path"] == old["output"]["path"]  # a path is not masked
    nowhere(new, number)


def test_a_change_inside_a_number_is_still_found(tmp_path: Path) -> None:
    # The comparison reads the text as shown; only the report is masked.
    one, two = not_corporate("900101", "1"), not_corporate("900101", "2")
    old = quoted(tmp_path / "old", f"대표자 번호는 {one}이다.\n")
    new = quoted(
        tmp_path / "new", f"대표자 번호는 {two}이다.\n", previous_docx=old["output"]["path"]
    )
    (change,) = new["text_changes"]["changes"]
    assert change["kind"] == "changed"
    assert change["before"] == change["after"] == ["대표자 번호는 90****-*******이다."]
    # The digits that differ are not reported either.
    assert (change["changed_from"], change["changed_to"]) == ("", "")
    nowhere(new, one)
    nowhere(new, two)


def test_locked_wording_that_differs_inside_a_number_does_not_report_its_digits(
    tmp_path: Path,
) -> None:
    # The piece that differs is a few digits: no shape is left to recognise there.
    one, two = not_corporate("900101", "1"), not_corporate("900101", "2")
    result = quoted(
        tmp_path,
        f"대표자 번호는 {two}이다. 주소는 가상이다.\n",
        locked_text=f"대표자 번호는 {one}이다. 주소는 가상이다.\n",
    )
    (missing,) = result["locked_text"]["findings"]
    shown = "대표자 번호는 90****-*******이다. 주소는 가상이다."
    assert (missing["kind"], missing["text"], missing["nearest"]["text"]) == (
        "missing",
        shown,
        shown,
    )
    assert (missing["locked_part"], missing["shown_part"]) == ("", "")
    nowhere(result, one)
    nowhere(result, two)


def test_a_number_that_is_the_differing_part_of_locked_wording_is_masked(tmp_path: Path) -> None:
    number = not_corporate("900101", "1")
    result = quoted(
        tmp_path,
        "대표자 번호는 따로 알린다. 주소는 가상이다.\n",
        locked_text=f"대표자 번호는 {number}이다. 주소는 가상이다.\n",
    )
    (missing,) = result["locked_text"]["findings"]
    assert (missing["locked_part"], missing["shown_part"]) == ("90****-*******이", "따로알린")
    nowhere(result, number)


def test_every_quoting_list_masks_the_number(tmp_path: Path) -> None:
    number = not_corporate("900101", "1")
    front = FRONT.replace("---\n\n", "tables:\n  - total_rows: [2]\n---\n\n", 1)
    body = (
        f"가나다물산 주식회사(이하 “회사”)의 대표자 번호는 {number}이다. "
        f"가나다물산 주식회사는 번호 {number}을 적었다.\n\n"
        f"본 건에 있어서는 번호 {number}을 대리은행과 에이전트에게 알린다.\n\n"
        f"| 구분 | 금액 |\n|---|---|\n| 가 | {number} |\n| 합계 | 100 |\n"
    )
    result = quoted(
        tmp_path,
        body,
        front=front,
        locked_text=f"본 건에 있어서는 번호 {number}을 대리은행과 에이전트에게 알리지 않는다.\n",
        document_checks=json.dumps(
            {"term_groups": {"대리": ["대리은행", "에이전트"]}, "required": ["준거법"]},
            ensure_ascii=False,
        ),
    )
    masked = "90****-*******"
    assert masked in result["abbreviation_reuse"][0]["context"]
    assert masked in result["prose_style"][0]["context"]
    assert masked in result["term_variants"]["findings"][0]["used"][0]["context"]
    (missing,) = result["locked_text"]["findings"]
    assert masked in missing["text"] and masked in missing["nearest"]["text"]
    assert masked in json.dumps(result["table_totals"], ensure_ascii=False)
    assert len(result["identifier_shapes"]) == 4
    nowhere(result, number)


def test_a_number_that_is_not_listed_is_quoted_as_written(tmp_path: Path) -> None:
    # Its last digit is not its check digit: no list masks it.
    result = quoted(tmp_path, f"번호는 {REVIEW_NUMBER}이다 [확인 필요: 출처].\n")
    assert result["identifier_shapes"] == []
    assert REVIEW_NUMBER in result["unresolved_markers"][0]["context"]


def test_masking_that_fails_is_recorded_and_changes_nothing_else(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import content_checks

    def broken(value: object) -> object:
        raise RuntimeError("no mask")

    monkeypatch.setattr(content_checks, "mask_identifiers", broken)
    source = tmp_path / "doc.md"
    source.write_text(FRONT + "글이다 [확인 필요: 출처].\n", encoding="utf-8")
    result = render_document(str(source), str(tmp_path / "render"))
    assert (result["ok"], result["status"]) == (True, "ready_for_review")
    assert len(result["unresolved_markers"]) == 1
    assert result["content_check_errors"] == [
        {"check": "identifier_masking", "code": "RuntimeError", "message": "no mask"}
    ]


def test_a_long_document_is_read_in_linear_time() -> None:
    document = Document()
    number = resident("900101", "123456")
    for index in range(20_000):
        document.add_paragraph(
            f"문단 {index}: 계좌 110-123-456789, 번호 {number}, 법인 110111-0000000."
        )
    document.add_paragraph("9" * 400_000 + " " + "900101-" * 50_000)
    started = time.perf_counter()
    found = identifier_shapes(document)
    assert time.perf_counter() - started < 60
    assert len(found) == 20_000


# ═══════════════════════════════════════════════════════════════════════════════
# A QUOTE CUT INSIDE A NUMBER (2026-12-20)
# ═══════════════════════════════════════════════════════════════════════════════

LETTER = (
    "---\nprofile: office-letter\ntitle: 가상 요청\ndocument_no: 가상-1\n"
    "sender:\n  organization: 주식회사 가상\n  signatory: 주식회사 가상 대표\n"
    "recipients:\n  - 가상 부서장\n---\n\n# 가상 요청\n\n"
)
FILLER = "가상의주소와가상의직함을쓰는글이며여기에는아무뜻도없는말을길게늘어놓았을뿐이라고적어둔다"
SYLLABLES = "가나다라마바사아자차카타파하거너더러머버서어저처커터퍼허고노도로모보"
# One paragraph per distance: a context reaches 30 characters, a number is 14 long.
GAPS = range(34)
# Paths and hashes name files; they hold no text of the document.
NOT_TEXT = {"path", "directory", "sha256"}
JOINERS = dict.fromkeys(map(ord, " \u00a0-‐‑–−－\u200b\ufffc"))


def distinct(seventh: str = "1") -> str:
    """A listed number whose digits stand nowhere else in a result."""
    for serial in range(94582, 100_000):
        number = resident("870623", f"{seventh}{serial}")
        if not is_corporate(number):
            return number
    raise AssertionError("no such number")


def no_digits_of(value: object, number: str, where: str = "result") -> None:
    """No string of a result holds four digits in a row of a number past the two a mask keeps."""
    if isinstance(value, dict):
        for key, item in value.items():
            if key not in NOT_TEXT:
                no_digits_of(item, number, f"{where}.{key}")
    elif isinstance(value, list):
        for index, item in enumerate(value):
            no_digits_of(item, number, f"{where}[{index}]")
    elif isinstance(value, str):
        hidden = "".join(character for character in number if character.isdigit())[2:]
        joined = value.translate(JOINERS)
        for start in range(len(hidden) - 3):
            assert hidden[start : start + 4] not in joined, where


def beside(name: str, number: str, sides: tuple[str, ...]) -> tuple[str, dict[str, str]]:
    """A document whose findings of one list stand at every distance from a number."""
    findings = {
        "unresolved_markers": lambda gap: "[확인 필요: 출처]",
        "office_notation": lambda gap: "오후 3시에",
        "abbreviation_reuse": lambda gap: "가나다물산 주식회사는",
        "term_variants": lambda gap: SYLLABLES[gap] + "은행",
        "prose_style": lambda gap: "본 건에 있어서는",
        "identifier_shapes": lambda gap: distinct("2"),
    }
    paragraphs = []
    if name == "abbreviation_reuse":
        paragraphs.append("가나다물산 주식회사(이하 “회사”)는 가상의 회사이다.")
    for gap in GAPS:
        finding = findings[name](gap)
        if "left" in sides:
            paragraphs.append(f"앞글 {number} {FILLER[:gap]} {finding} 뒷글이다.")
        if "right" in sides:
            paragraphs.append(f"앞글이다 {finding} {FILLER[:gap]} {number} 뒷글이다.")
    options = {}
    if name == "term_variants":
        paragraphs.extend(f"{syllable}기관도 있다." for syllable in SYLLABLES)
        groups = {syllable: [syllable + "은행", syllable + "기관"] for syllable in SYLLABLES}
        options["document_checks"] = json.dumps({"term_groups": groups}, ensure_ascii=False)
    if "[^1]" in number:
        paragraphs.append("[^1]: 가상의 각주이다.")
    return "\n\n".join(paragraphs) + "\n", options


def entries(result: dict, name: str) -> list:
    return result[name]["findings"] if name == "term_variants" else result[name]


QUOTING = [
    "unresolved_markers",
    "office_notation",
    "abbreviation_reuse",
    "term_variants",
    "prose_style",
    "identifier_shapes",
]


@pytest.mark.parametrize("side", ["left", "right"])
@pytest.mark.parametrize("name", QUOTING)
def test_a_context_cut_inside_a_number_does_not_show_its_digits(
    tmp_path: Path, name: str, side: str
) -> None:
    # A piece of a number has no shape to recognise once it is cut.
    number = distinct()
    body, options = beside(name, number, (side,))
    result = quoted(tmp_path, body, front=LETTER if name == "office_notation" else FRONT, **options)
    listed = len(GAPS) * (2 if name == "identifier_shapes" else 1)
    assert len(result["identifier_shapes"]) == listed
    assert len(entries(result, name)) == listed
    no_digits_of(result, number)
    no_digits_of(result, distinct("2"))


@pytest.mark.parametrize("inside", ["\u200b", "[^1]"], ids=["zero-width space", "note mark"])
@pytest.mark.parametrize("name", QUOTING)
def test_a_number_read_through_what_word_does_not_show_is_masked_in_a_context(
    tmp_path: Path, name: str, inside: str
) -> None:
    # `identifier_shapes` reads a number through a note mark or a zero-width
    # character, so a context is masked through them as well, whole or cut.
    number = distinct()
    body, options = beside(name, number[:7] + inside + number[7:], ("left", "right"))
    result = quoted(tmp_path, body, front=LETTER if name == "office_notation" else FRONT, **options)
    assert len(result["identifier_shapes"]) == 2 * len(GAPS) * (
        2 if name == "identifier_shapes" else 1
    )
    no_digits_of(result, number)


def test_header_markers_that_differ_only_in_a_number_are_both_listed() -> None:
    # Markers of two headers are one when their contexts read the same: the
    # contexts as shown are compared, not the masked ones.
    one, two = distinct("1"), distinct("2")
    document = Document()
    document.sections[0].header.paragraphs[0].text = f"번호 {one} [확인 필요: 출처]"
    document.add_section()
    document.sections[1].header.is_linked_to_previous = False
    document.sections[1].header.paragraphs[0].text = f"번호 {two} [확인 필요: 출처]"
    document.add_section()
    document.sections[2].header.is_linked_to_previous = False
    document.sections[2].header.paragraphs[0].text = f"번호 {one} [확인 필요: 출처]"
    found = unresolved_markers(document)
    assert [marker["context"] for marker in found] == ["번호 87****-******* [확인 필요: 출처]"] * 2


def test_many_markers_beside_numbers_in_one_paragraph_are_quoted_in_linear_time() -> None:
    number = distinct()
    document = Document()
    hidden = number[:7] + "\u200b" + number[7:]
    document.add_paragraph(f"{number} [확인 필요: 출처] {hidden} " * 20_000)
    started = time.perf_counter()
    found = unresolved_markers(document)
    assert time.perf_counter() - started < 10
    assert len(found) == 20_000
    no_digits_of(found, number)


@pytest.mark.parametrize("inside", ["", "\u200b"], ids=["as written", "zero-width space"])
def test_a_number_in_a_heading_is_masked_in_every_entry_under_it(
    tmp_path: Path, inside: str
) -> None:
    number = distinct()
    written = number[:7] + inside + number[7:]
    result = quoted(tmp_path, f"## 대표자 {written}\n\n글이다 [확인 필요: 출처].\n")
    heading = f"대표자 87****-{inside}*******"
    assert [entry["heading"] for entry in result["identifier_shapes"]] == [heading]
    assert [entry["heading"] for entry in result["unresolved_markers"]] == [heading]
    no_digits_of(result, number)


@pytest.mark.parametrize("inside", ["\u200b", "[^1]"], ids=["zero-width space", "note mark"])
def test_a_marker_that_holds_a_number_read_through_what_word_does_not_show_is_masked(
    tmp_path: Path, inside: str
) -> None:
    number = distinct()
    written = number[:7] + inside + number[7:]
    note = "\n[^1]: 가상의 각주이다.\n" if inside == "[^1]" else ""
    result = quoted(tmp_path, f"글이다 [확인 필요: {written}].\n{note}")
    (marker,) = result["unresolved_markers"]
    shown = marker["marker"]
    assert shown.startswith("[확인 필요: 87****-") and shown.endswith("*******]")
    assert len(result["identifier_shapes"]) == 1
    no_digits_of(result, number)


def partly_code(number: str) -> str:
    """A number whose third and fourth digits are inline code."""
    return f"{number[:2]}`{number[2:4]}`{number[4:]}"


@pytest.mark.parametrize("name", ["term_variants", "prose_style"])
def test_a_number_partly_in_inline_code_is_masked_where_wording_is_quoted(
    tmp_path: Path, name: str
) -> None:
    # The wording checks do not read code, so what they quote of such a
    # number is a piece of it; `identifier_shapes` reads the whole number.
    number = distinct()
    body, options = beside(name, partly_code(number), ("left", "right"))
    result = quoted(tmp_path, body, **options)
    assert len(result["identifier_shapes"]) == 2 * len(GAPS)
    assert len(entries(result, name)) == (len(GAPS) if name == "term_variants" else 2 * len(GAPS))
    no_digits_of(result, number)


def test_a_number_partly_in_inline_code_is_masked_in_a_table_cell_given_as_an_example(
    tmp_path: Path,
) -> None:
    number = distinct()
    written = partly_code(number)
    result = quoted(
        tmp_path,
        "| 구분 | 내용 |\n|---|---|\n"
        f"| 가 | 대표자 번호 {written} 를 기재한다. |\n"
        f"| 나 | 대표자 번호 {written} 를 기재함 |\n"
        "| 다 | 대표자의 주소를 따로 기재한다. |\n",
    )
    (mixed,) = result["prose_style"]
    assert mixed["examples"] == [
        "대표자 번호 87**-******* 를 기재한다.",
        "대표자 번호 87**-******* 를 기재함",
    ]
    assert (mixed["sentences"], mixed["nominal"]) == (2, 1)
    no_digits_of(result, number)
