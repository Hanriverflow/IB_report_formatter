"""Decision layouts, institution settings, and common offline review contracts."""

import json
from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document

from data_spec import DataError
from report_layout import recommend
from scripts.agent_render import render_document
from scripts.data_report import generate
from scripts.practice_cases import materialize
from tools.report_jobs import Task

SAMPLES = Path(__file__).resolve().parents[1] / "samples"
DESIGN = SAMPLES / "design"


def test_approved_design_and_short_paired_table_reach_word(tmp_path: Path) -> None:
    job = tmp_path / "job"
    result = generate(
        SAMPLES / "data/dcm.json",
        job,
        presentation=DESIGN / "decision.json",
        institution=DESIGN / "blue.yaml",
    )
    doc = Document(result["document"])
    assert "가상증권" in doc.sections[0].header._element.xml
    assert "153A61" in doc.tables[1]._tbl.xml
    assert doc.tables[1]._tbl.xpath(".//w:drawing")
    assert len(doc.tables) == 8 and len(doc.tables[1].columns) == 4
    assert result["delivery_readiness"]["blockers"] == {"unresolved_markers": 1}
    report = json.loads((job / "render/result.json").read_text("utf-8"))
    assert report["table_totals_checked"] == 1 and not report["table_totals"]
    assert (job / "institution.yaml").read_bytes() == (DESIGN / "blue.yaml").read_bytes()
    book = (job / "render/review.html").read_text("utf-8")
    assert "제출 보류" in book and "미확정 표시" in book and "2개 대조" in book
    assert "수요예측 결과" not in book and "가상전자" not in book


def test_customer_proposal_needs_supplied_notices(tmp_path: Path) -> None:
    spec = json.loads((DESIGN / "decision.json").read_text("utf-8"))
    spec.update(purpose="proposal", paired=False)
    layout = tmp_path / "layout.json"
    layout.write_text(json.dumps(spec), "utf-8")
    with pytest.raises(DataError, match="기관"):
        generate(SAMPLES / "data/dcm.json", tmp_path / "denied", presentation=layout)
    result = generate(
        SAMPLES / "data/dcm.json",
        tmp_path / "proposal",
        presentation=layout,
        institution=DESIGN / "green.yaml",
    )
    doc = Document(result["document"])
    assert "가상금융 심의 자료 예시" in doc.element.xml
    assert "실제 대출 약정" in doc.element.xml
    assert "153A61" not in doc.tables[0]._tbl.xml


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("basis", "자동 추정"),
        ("metrics", ["total", "bonds", "unknown"]),
        ("metrics", ["total", "bonds", "bonds"]),
        ("risks", [["항목 수 부족"]]),
        ("request", "![파일](누출.png)"),
        ("purpose", "credit"),
        ("paired", "false"),
    ],
)
def test_invalid_decision_settings_do_not_save(
    tmp_path: Path, field: str, value: str | list[str] | list[list[str]]
) -> None:
    spec = json.loads((DESIGN / "decision.json").read_text("utf-8"))
    spec[field] = value
    layout = tmp_path / "bad.json"
    layout.write_text(json.dumps(spec), "utf-8")
    with pytest.raises(DataError):
        generate(SAMPLES / "data/dcm.json", tmp_path / "out", presentation=layout)
    assert not (tmp_path / "out").exists()


def test_house_cannot_replace_explicit_institution(tmp_path: Path) -> None:
    (tmp_path / "house.yaml").write_bytes((DESIGN / "blue.yaml").read_bytes())
    md = tmp_path / "report.md"
    md.write_text(
        "---\nprofile: ib-memo\ncompany: 다른기관\nhouse: house.yaml\n---\n본문입니다.", "utf-8"
    )
    result = render_document(str(md), str(tmp_path / "out"))
    assert not result["ok"] and "conflicts" in result["diagnostics"][0]["message"]
    assert not (tmp_path / "out/document.docx").exists()


def test_long_and_short_recommendations_keep_their_scope() -> None:
    assert not recommend("executive", 1).cover
    assert not recommend("credit", 5).toc
    assert recommend("credit", 6).cover and recommend("credit", 6).toc
    assert "부록" in recommend("pf", 16).advice
    assert recommend("proposal", 2).disclaimer


def test_desktop_job_and_revision_use_same_checks(tmp_path: Path) -> None:
    options = {"source": str(SAMPLES / "data/dcm.json")}
    doc, page, summary = Task(options, tmp_path, True, False).run()
    assert doc and doc.is_file() and "기준값 2개" in summary
    assert "외부용 사본" in page.read_text("utf-8")
    directory = str(doc.parent.parent)
    fields = {"source": directory, "previous": directory, "id": "memo", "version": "1"}
    _, changes, review = Task(fields, tmp_path / "history", False, True).run()
    assert "입력 변경 0건" in review and "문구 0구간" in changes.read_text("utf-8")


def test_training_cases_have_independent_amounts_and_reject_injected_errors(tmp_path: Path) -> None:
    root = tmp_path / "cases"
    materialize(root)
    cases = sorted(root.iterdir())
    assert len(cases) == 10
    for job in cases:
        with pytest.raises(DataError, match="대조값"):
            generate(
                job / "오류.json",
                job / "bad",
                workbook=job / "원자료/재무제표.xlsx",
                presentation=job / "구성.json",
            )
        assert not (job / "bad").exists()
    for index in (4, 6, 8):
        job = cases[index]
        result = generate(
            job / "수정.json",
            job / "report",
            workbook=job / "원자료/수정.xlsx",
            presentation=job / "구성.json",
            external=True,
        )
        assert result["compared"] == 2 and result["formulas"] == 2
        with ZipFile(result["document"]) as package:
            data = b"".join(package.read(name) for name in package.namelist())
        assert b"INTERNAL_ONLY_TEST" not in data and b"ibrep.checks" not in data


def test_presentation_and_source_texts_reach_word_as_written(tmp_path: Path) -> None:
    """2026-12-20 review: `$`, `*`, `_`, `^` and `~` were read as Markdown and dropped."""
    request = "발행 규모 $100 또는 $200 중 하나를 결정해 주십시오."
    conclusion = "산식은 면적*단가*수량 기준이며 한도 _전액_ 인출을 가정합니다."
    cells = ["5%^주1^ 적용", "H~2~ 기준", "참조 @tbl-a 및 @FIG-b 확인"]
    spec = json.loads((DESIGN / "decision.json").read_text("utf-8"))
    spec.update(request=request, conclusion=conclusion, conditions=[cells])
    layout = tmp_path / "layout.json"
    layout.write_text(json.dumps(spec), "utf-8")
    brief = json.loads((SAMPLES / "data/dcm.json").read_text("utf-8"))
    brief["sources"]["maturity"]["name"] = "가상 _만기표_ 자료"
    path = tmp_path / "brief.json"
    path.write_text(json.dumps(brief), "utf-8")

    result = generate(path, tmp_path / "job", presentation=layout)

    doc = Document(result["document"])
    shown = "\n".join(
        [p.text for p in doc.paragraphs]
        + [p.text for t in doc.tables for c in t._cells for p in c.paragraphs]
    )
    for text in (request, conclusion, *cells):
        assert text in shown
    assert shown.count("가상 _만기표_ 자료") >= 3 and "가상 만기표 자료" not in shown
    assert "<w:i/>" not in doc.element.xml and "w:vertAlign" not in doc.element.xml


@pytest.mark.parametrize("pages", [2, 8])
def test_a_subject_with_an_underscore_is_titled_once_and_as_written(
    tmp_path: Path, pages: int
) -> None:
    """Final review of 2026-12-20: an escaped title heading no longer matched the title."""
    brief = json.loads((SAMPLES / "data/dcm.json").read_text("utf-8"))
    brief["subject"] = "가상_전자"
    path = tmp_path / "brief.json"
    path.write_text(json.dumps(brief), "utf-8")
    spec = json.loads((DESIGN / "decision.json").read_text("utf-8"))
    spec["pages"] = pages
    layout = tmp_path / "layout.json"
    layout.write_text(json.dumps(spec), "utf-8")
    plain = generate(SAMPLES / "data/dcm.json", tmp_path / "plain", presentation=layout)

    result = generate(path, tmp_path / "job", presentation=layout)

    def titles(document: str, subject: str) -> list[str]:
        doc = Document(document)
        assert not [p.text for p in doc.paragraphs if "\\" in p.text]
        return [p.style.name for p in doc.paragraphs if p.text.startswith(subject + " ")]

    assert titles(result["document"], "가상_전자") == titles(plain["document"], "가상전자") != []
