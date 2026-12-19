"""The selected IB notice must be the one in the saved document."""

from pathlib import Path

import pytest
from docx import Document

from document_profiles import RenderOptions
from ib_renderer import IBDocumentRenderer
from input_safety import StrictValidationError
from md_parser import parse_markdown_file
from scripts.agent_render import render_document

HOUSE = """cover_notice: 표지 전용 안내
disclaimer: |
  이 문서는 가상 자료입니다.
  제시 조건은 협의 중입니다.
confidentiality: 배포 범위를 확인해 주세요!
approval: 가상 심사부서의 별도 검토가 필요합니다.
"""


def source(tmp_path: Path, options: str) -> Path:
    path = tmp_path / "report.md"
    path.write_text(
        "---\nprofile: ib-report\ntitle: 가상 보고서\ncompany: 가상증권\n"
        f"{options}\n---\n## 검토\n\n본문입니다.",
        encoding="utf-8",
    )
    return path


def test_default_report_no_longer_assumes_a_bank_or_an_approval(tmp_path: Path) -> None:
    result = render_document(str(source(tmp_path, "")), str(tmp_path / "out"))
    doc = Document(result["output"]["path"])
    assert "당행" not in doc.element.xml and "여신심의위원회" not in doc.element.xml
    assert [p.text for p in doc.paragraphs].count("면책 조항") == 1


def test_relative_report_house_replaces_not_appends_and_protects_wording(tmp_path: Path) -> None:
    (tmp_path / "terms.yaml").write_text(HOUSE, "utf-8")
    path = source(tmp_path, "house: terms.yaml")
    result = render_document(str(path), str(tmp_path / "out"))
    assert result["ok"] and not result["prose_style"]
    document = Document(result["output"]["path"])
    assert [t.cell(0, 0).text for t in document.tables if len(t.rows) == 1] == ["표지 전용 안내"]
    text = [p.text for p in document.paragraphs]
    assert "이 문서는 가상 자료입니다." in text and "제시 조건은 협의 중입니다." in text
    assert text.count("가상 심사부서의 별도 검토가 필요합니다.") == 1
    assert "배포 범위를 확인해 주세요!" in text
    assert "당행" not in document.element.xml


def test_only_supplied_notices_and_operator_override_win(tmp_path: Path) -> None:
    path = source(tmp_path, "house: missing.yaml")
    house = tmp_path / "chosen.yaml"
    house.write_text("disclaimer: 지정한 고지입니다.", "utf-8")
    model = parse_markdown_file(str(path))
    doc = IBDocumentRenderer(options=RenderOptions(house=str(house))).render(model)
    assert "지정한 고지입니다." in doc.element.xml
    assert "승인" not in doc.element.xml and "당행" not in doc.element.xml
    assert not any(len(t.columns) == 1 for t in doc.tables)
    suppressed = IBDocumentRenderer(
        options=RenderOptions(house=str(house), include_disclaimer=False)
    ).render(model)
    assert "지정한 고지입니다." not in suppressed.element.xml


@pytest.mark.parametrize(
    "invalid",
    ["[]", "disclaimer: null", "disclaimer: ' '", HOUSE + "typo: text", 'disclaimer: "x\\0"'],
)
def test_malformed_notice_never_falls_back_to_builtin_wording(tmp_path: Path, invalid: str) -> None:
    house = tmp_path / "bad.yaml"
    house.write_text(invalid, "utf-8")
    model = parse_markdown_file(str(source(tmp_path, "house: bad.yaml")))
    with pytest.raises(StrictValidationError):
        IBDocumentRenderer().render(model)
    with pytest.raises(ValueError) as exc:
        IBDocumentRenderer(options=RenderOptions(house=str(house))).render(model)
    assert not isinstance(exc.value, StrictValidationError)


def test_document_cannot_read_an_outside_notice(tmp_path: Path) -> None:
    folder = tmp_path / "work"
    folder.mkdir()
    (tmp_path / "private.yaml").write_text(HOUSE, "utf-8")
    path = source(folder, "house: ../private.yaml")
    result = render_document(str(path), str(tmp_path / "out"))
    assert not result["ok"] and result["output"]["path"] is None
    assert "asset_outside_root" in [item["code"] for item in result["diagnostics"]]


def test_only_visible_notice_references_are_checked(tmp_path: Path) -> None:
    (tmp_path / "house.yaml").write_text(HOUSE + 'copyright: "See @tbl-other"', "utf-8")
    model = parse_markdown_file(str(source(tmp_path, "house: house.yaml")))
    with pytest.raises(StrictValidationError, match="@tbl-other"):
        IBDocumentRenderer(options=RenderOptions(strict=True)).render(model)
    hidden = RenderOptions(include_disclaimer=False, strict=True)
    assert "@tbl-other" not in IBDocumentRenderer(options=hidden).render(model).element.xml
