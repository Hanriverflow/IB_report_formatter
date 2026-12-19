"""An IB profile's built-in defaults must never impersonate an author."""

from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document

from document_model import DocumentMetadata, DocumentModel
from document_profiles import RenderOptions
from ib_renderer import IBDocumentRenderer
from md_parser import parse_markdown_file


@pytest.mark.parametrize("profile", ["ib-report", "ib-memo"])
@pytest.mark.parametrize("fields", ["", "company:\nanalyst:\n", "company: ''\nanalyst: ''\n"])
def test_omitted_identity_never_reaches_any_word_part(
    tmp_path: Path, profile: str, fields: str
) -> None:
    path = tmp_path / "input.md"
    path.write_text(f"---\nprofile: {profile}\ntitle: 심사\n{fields}---\n## 요약\n\n본문", "utf-8")
    renderer = IBDocumentRenderer(options=RenderOptions(strict=True))
    doc = renderer.render(parse_markdown_file(str(path)))
    saved = tmp_path / "saved.docx"
    doc.save(saved)
    with ZipFile(saved) as package:
        xml = b"".join(package.read(p) for p in package.namelist() if p.endswith(".xml"))
    for unexpected in ("Korea Development Bank", "DCM Team 1", "작성자:", "All rights reserved."):
        assert unexpected.encode() not in xml
    assert "None" not in Document(saved).sections[0].header.paragraphs[0].text


def test_explicit_identity_equal_to_old_default_survives_another_label(tmp_path: Path) -> None:
    path = tmp_path / "report.md"
    path.write_text(
        "---\nprofile: ib-report\ntitle: 보고서\ncompany: Korea Development Bank\n"
        "analyst: DCM Team 1\n---\n**작성자:** 다른 사람\n\n**기관:** 다른 기관\n",
        "utf-8",
    )
    model = parse_markdown_file(str(path))
    doc = IBDocumentRenderer().render(model)
    cells = [cell.text for table in doc.tables for row in table.rows for cell in row.cells]
    assert "DCM Team 1" in cells and "Korea Development Bank" in cells
    assert doc.sections[0].header.paragraphs[0].text.startswith("Korea Development Bank")


def test_api_defaults_do_not_displace_deliberately_supplied_values() -> None:
    renderer = IBDocumentRenderer(options=RenderOptions(profile="ib-memo"))
    doc = renderer.render(DocumentModel())
    assert "Korea Development Bank" not in doc.sections[0].header.paragraphs[0].text
    assert not any("작성자:" in p.text for p in doc.paragraphs)
    explicit = DocumentMetadata(company="Korea Development Bank", analyst="DCM Team 1")
    named = renderer.render(DocumentModel(metadata=explicit))
    assert "작성자: DCM Team 1" in [p.text for p in named.paragraphs]
    assert "Korea Development Bank" in named.sections[0].header.paragraphs[0].text
