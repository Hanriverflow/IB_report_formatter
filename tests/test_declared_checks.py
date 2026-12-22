"""Declared term groups and required items (hangeul-gosu H12, H13); fictional data only.

`--document-checks` gives the runner a JSON object. `term_groups` names
expressions an author has decided are one thing; the result lists a group
shown in two or more forms. `required` names expressions the document must
show; the result lists those it does not. Nothing is inferred from the text,
and neither list changes `ok` or the document. Every document here is parsed
and rendered by the real runner.
"""

import json
import re
import time
from pathlib import Path

import pytest
from docx import Document

from content_checks import required_items, term_variants
from scripts.agent_render import main, render_document

FRONT = "---\nprofile: business-report\ntitle: 가상 대출 조건 검토\ncompany: 가나다물산\n---\n\n"
BODY = (
    "# 1. 개요\n\n"
    "가나다물산 주식회사는 라마바은행과 대출약정을 맺는다. 대출 약정의 금액은 100억원이다.\n\n"
    "# 2. 조건\n\n"
    "| 구분 | 내용 |\n|---|---|\n| 약정 | 대출약정서에 따른다 |\n| 담보 | 여신약정 체결일에 정한다 |\n\n"
    "차주는 기한의 이익을 잃을 수 있다.[^1] 명령은 `대출  약정`으로 적는다.\n\n"
    "```\n여신 약정 = 대출약정\n```\n\n"
    "[^1]: 대출약정의 해지 사유를 말한다.\n"
)
GROUPS = {
    "대출약정": ["대출약정", "대출 약정", "여신약정", "여신 약정"],
    "차주": ["차주", "채무자"],
}
SEEDED = {
    "group": "대출약정",
    "used": [
        {
            "text": "대출약정",
            "count": 3,
            "part": "body",
            "heading": "1. 개요",
            "context": "가나다물산 주식회사는 라마바은행과 대출약정을 맺는다. 대출 약정의 금액은 100억원이다.",
        },
        {
            "text": "대출 약정",
            "count": 1,
            "part": "body",
            "heading": "1. 개요",
            "context": "가나다물산 주식회사는 라마바은행과 대출약정을 맺는다. 대출 약정의 금액은 100억원이다.",
        },
        {
            "text": "여신약정",
            "count": 1,
            "part": "body",
            "heading": "2. 조건",
            "context": "여신약정 체결일에 정한다",
        },
    ],
}


def run(tmp_path: Path, declared, body: str = BODY, name: str = "doc") -> dict:
    tmp_path.mkdir(parents=True, exist_ok=True)
    source = tmp_path / f"{name}.md"
    source.write_text(FRONT + body, encoding="utf-8")
    options = {}
    if declared is not None:
        checks = tmp_path / f"{name}-checks.json"
        text = declared if isinstance(declared, str) else json.dumps(declared, ensure_ascii=False)
        checks.write_text(text, encoding="utf-8")
        options["document_checks"] = str(checks)
    return render_document(str(source), str(tmp_path / f"render-{name}"), **options)


# ═══════════════════════════════════════════════════════════════════════════════
# TERM GROUPS
# ═══════════════════════════════════════════════════════════════════════════════


def test_a_group_shown_in_several_forms_is_listed_with_each_form(tmp_path: Path) -> None:
    result = run(tmp_path, {"term_groups": GROUPS})
    entry = result["term_variants"]
    assert result["ok"] is True and result["content_check_errors"] == []
    assert (entry["status"], entry["checked"]) == ("checked", 2)
    # `차주` is shown in one form only; code (`대출  약정`, the panel) is not read;
    # `대출약정서` in the table holds `대출약정`, which is counted there.
    assert entry["findings"] == [SEEDED]
    assert entry["path"].endswith("doc-checks.json") and len(entry["sha256"]) == 64
    assert result["required_items"]["status"] == "not_declared"


def test_the_longer_expression_is_read_where_two_start_together(tmp_path: Path) -> None:
    body = "# 장\n\n대출약정서를 쓴다. 대출약정서의 별지도 쓴다. 대출약정은 따로 없다.\n"
    result = run(tmp_path, {"term_groups": {"문서": ["대출약정", "대출약정서"]}}, body)
    (finding,) = result["term_variants"]["findings"]
    assert [(used["text"], used["count"]) for used in finding["used"]] == [
        ("대출약정", 1),
        ("대출약정서", 2),
    ]


def test_one_form_or_none_lists_nothing(tmp_path: Path) -> None:
    groups = {"대출약정": ["대출약정", "론 어그리먼트"], "없는 말": ["가상어", "허구어"]}
    result = run(tmp_path, {"term_groups": groups})
    assert result["term_variants"]["findings"] == [] and result["term_variants"]["checked"] == 2


def test_headers_and_notes_are_read(tmp_path: Path) -> None:
    result = run(tmp_path, {"term_groups": {"회사": ["가나다물산 주식회사", "가나다물산"]}})
    (finding,) = result["term_variants"]["findings"]
    places = {used["text"]: (used["count"], used["part"]) for used in finding["used"]}
    assert places["가나다물산 주식회사"] == (1, "body")
    assert places["가나다물산"][1] == "header"


def test_spacing_in_the_text_and_the_declaration_is_one_space(tmp_path: Path) -> None:
    body = "# 장\n\n대출 약정과 대출   약정, 그리고 대출약정이다.\n"
    result = run(tmp_path, {"term_groups": {"약정": ["대출  약정", "대출약정"]}}, body)
    (finding,) = result["term_variants"]["findings"]
    assert [(used["text"], used["count"]) for used in finding["used"]] == [
        ("대출 약정", 2),
        ("대출약정", 1),
    ]


@pytest.mark.parametrize(
    ("groups", "message"),
    [
        (["대출약정"], "term_groups must be an object of group names"),
        ({"약정": "대출약정"}, "term_groups['약정'] must be a list of strings"),
        ({"약정": ["대출약정"]}, "term_groups['약정'] must hold 2 to 20 expressions"),
        ({"약정": ["대출약정", "대출약정 "]}, "term_groups['약정'] holds an expression twice"),
        ({"약정": ["대출약정", ""]}, "holds an empty expression or one over 60 characters"),
        ({"약정": ["대출약정", "가" * 61]}, "holds an empty expression or one over 60 characters"),
        ({"약정": ["대출약정", 3]}, "term_groups['약정'] must be a list of strings"),
        ({f"묶음 {index}": ["가", "나"] for index in range(201)}, "more than 200 groups"),
    ],
)
def test_a_declaration_of_the_wrong_shape_fails_the_check_only(
    tmp_path: Path, groups, message: str
) -> None:
    result = run(tmp_path, {"term_groups": groups, "required": ["담보"]})
    assert result["ok"] is True and result["status"] == "ready_for_review"
    assert result["term_variants"]["status"] == "failed"
    assert result["term_variants"]["findings"] == []
    (error,) = result["content_check_errors"]
    assert error["check"] == "term_variants" and message in error["message"]
    # The other declaration is still read.
    assert result["required_items"]["status"] == "checked"


# ═══════════════════════════════════════════════════════════════════════════════
# REQUIRED ITEMS
# ═══════════════════════════════════════════════════════════════════════════════

REQUIRED = [
    "담보",
    "기한의이익",  # whitespace aside
    {"name": "기한이익 상실", "any": ["기한이익 상실", "기한의 이익을 잃"]},
    "준거법",
    {"name": "관할", "any": ["관할 법원", "전속관할"]},
    "여신 약정 = 대출약정",  # shown only as code
    "100억원이다.차주는",  # across two paragraphs
    "해지 사유",  # a footnote
]


def test_each_item_not_shown_is_listed(tmp_path: Path) -> None:
    result = run(tmp_path, {"required": REQUIRED})
    entry = result["required_items"]
    assert result["ok"] is True and result["content_check_errors"] == []
    assert (entry["status"], entry["checked"]) == ("checked", 8)
    for missing in (
        {"name": "준거법", "any": ["준거법"]},
        {"name": "관할", "any": ["관할 법원", "전속관할"]},
        {"name": "여신 약정 = 대출약정", "any": ["여신 약정 = 대출약정"]},
        {"name": "100억원이다.차주는", "any": ["100억원이다.차주는"]},
    ):
        assert missing in entry["findings"]
    assert len(entry["findings"]) == 4
    assert result["term_variants"]["status"] == "not_declared"


def test_all_items_shown_lists_nothing(tmp_path: Path) -> None:
    entry = run(tmp_path, {"required": ["담보", "라마바은행", "가나다물산"]})["required_items"]
    assert entry["findings"] == [] and entry["checked"] == 3


@pytest.mark.parametrize(
    ("required", "message"),
    [
        ({"담보": True}, "required must be a list"),
        ([3], "required[1] must be an expression or an object with name and any"),
        ([{"name": "담보"}], "required[1] must be an expression or an object with name and any"),
        ([{"name": " ", "any": ["담보"]}], "required[1] must be an expression or an object"),
        ([{"name": "담보", "any": []}], "required[1].any must hold 1 to 20 expressions"),
        (["담보", ""], "required[2] holds an empty expression"),
        (["가"] * 501, "required holds more than 500 items"),
    ],
)
def test_required_of_the_wrong_shape_fails_the_check_only(
    tmp_path: Path, required, message: str
) -> None:
    result = run(tmp_path, {"required": required})
    assert result["ok"] is True
    assert result["required_items"]["status"] == "failed"
    (error,) = result["content_check_errors"]
    assert error["check"] == "required_items" and message in error["message"]


# ═══════════════════════════════════════════════════════════════════════════════
# THE RUNNER
# ═══════════════════════════════════════════════════════════════════════════════


def test_without_the_option_nothing_is_read(tmp_path: Path) -> None:
    result = run(tmp_path, None)
    untouched = {"status": "not_requested", "checked": 0, "findings": []}
    assert result["term_variants"] == untouched and result["required_items"] == untouched


@pytest.mark.parametrize(
    ("declared", "message"),
    [
        ("[]", "Document checks must be a JSON object"),
        ('{"term_groups": {}, "banned": []}', "Unknown document checks: banned"),
        ('{"required": [], "required": ["담보"]}', "Duplicate key in document checks: required"),
        ('{"term_groups": {"약정": ["가", "나"], "약정": ["다", "라"]}}', "Duplicate key"),
        ("{", "Expecting property name"),
    ],
)
def test_a_file_that_cannot_be_used_fails_both_entries(
    tmp_path: Path, declared: str, message: str
) -> None:
    result = run(tmp_path, declared)
    assert result["ok"] is True and result["status"] == "ready_for_review"
    assert result["term_variants"]["status"] == result["required_items"]["status"] == "failed"
    (error,) = result["content_check_errors"]
    assert error["check"] == "document_checks" and message in error["message"]


@pytest.mark.parametrize("encoding", ["euc-kr", "cp949"])
def test_a_file_saved_in_a_korean_code_page_is_read(tmp_path: Path, encoding: str) -> None:
    source = tmp_path / "doc.md"
    source.write_text(FRONT + BODY, encoding="utf-8")
    declared = {"term_groups": GROUPS, "required": ["담보", "준거법"]}
    checks = tmp_path / "checks.json"
    checks.write_bytes(json.dumps(declared, ensure_ascii=False).encode(encoding))
    result = render_document(str(source), str(tmp_path / "render"), document_checks=str(checks))
    assert result["ok"] is True and result["content_check_errors"] == []
    assert result["term_variants"]["status"] == result["required_items"]["status"] == "checked"
    assert result["term_variants"]["findings"] == [SEEDED]
    assert result["required_items"]["findings"] == [{"name": "준거법", "any": ["준거법"]}]


def test_a_missing_file_fails_both_entries(tmp_path: Path) -> None:
    source = tmp_path / "doc.md"
    source.write_text(FRONT + BODY, encoding="utf-8")
    result = render_document(
        str(source), str(tmp_path / "render"), document_checks=str(tmp_path / "none.json")
    )
    assert result["ok"] is True
    assert result["term_variants"]["status"] == result["required_items"]["status"] == "failed"
    assert [error["check"] for error in result["content_check_errors"]] == ["document_checks"]


def test_the_lists_never_change_ok_or_the_document(tmp_path: Path) -> None:
    plain = run(tmp_path, None, name="plain")
    checked = run(tmp_path, {"term_groups": GROUPS, "required": ["준거법"]}, name="checked")
    assert checked["term_variants"]["findings"] and checked["required_items"]["findings"]
    assert (checked["ok"], checked["status"], checked["diagnostics"]) == (
        plain["ok"],
        plain["status"],
        plain["diagnostics"],
    )
    from zipfile import ZipFile

    def parts(path: str) -> dict[str, bytes]:
        with ZipFile(path) as package:
            return {
                # A code panel's bookmark name is drawn anew on every render.
                n: re.sub(rb"_ibrep_CODE_BLOCK_[0-9a-f]+", b"", package.read(n))
                for n in package.namelist()
                if n != "docProps/core.xml"
            }

    assert parts(checked["output"]["path"]) == parts(plain["output"]["path"])


def test_the_command_line_takes_the_option(tmp_path: Path, capsys: pytest.CaptureFixture) -> None:
    (tmp_path / "doc.md").write_text(FRONT + BODY, encoding="utf-8")
    (tmp_path / "checks.json").write_text(
        json.dumps({"term_groups": GROUPS, "required": ["준거법"]}, ensure_ascii=False),
        encoding="utf-8",
    )
    code = main(
        [
            str(tmp_path / "doc.md"),
            "--output-dir",
            str(tmp_path / "render-cli"),
            "--document-checks",
            str(tmp_path / "checks.json"),
        ]
    )
    printed = json.loads(capsys.readouterr().out)
    assert code == 0 and printed["term_variants"]["findings"] == [SEEDED]
    assert printed["required_items"]["findings"] == [{"name": "준거법", "any": ["준거법"]}]


def test_the_checks_file_may_not_lie_in_the_output_directory(tmp_path: Path) -> None:
    source = tmp_path / "doc.md"
    source.write_text(FRONT + BODY, encoding="utf-8")
    output = tmp_path / "render-01"
    result = render_document(str(source), str(output), document_checks=str(output / "c.json"))
    assert result["ok"] is False and not output.exists()


def test_many_groups_and_items_are_read_in_time() -> None:
    document = Document()
    for index in range(20_000):
        document.add_paragraph(f"가상 문단 {index}은 대출약정과 대출 약정을 함께 적는다.")
    groups = {f"묶음 {index}": [f"문단 {index}은", f"문단 {index} 은"] for index in range(199)}
    groups["약정"] = ["대출약정", "대출 약정"]
    started = time.perf_counter()
    found, checked = term_variants(document, groups)
    missing, read = required_items(document, [f"없는 말 {index}" for index in range(500)])
    assert time.perf_counter() - started < 60
    assert checked == 200 and [finding["group"] for finding in found] == ["약정"]
    assert found[0]["used"][0]["count"] == found[0]["used"][1]["count"] == 20_000
    assert read == 500 and len(missing) == 500
