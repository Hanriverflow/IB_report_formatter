"""Undefined explicit markers stay visible, never orphaned Word references."""

from io import BytesIO

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT

from document_profiles import RenderOptions
from docx_audit import inspect_document_issues
from ib_renderer import IBDocumentRenderer
from input_safety import StrictValidationError
from md_parser import Element, ElementType, MarkdownParser, Paragraph, TextRun


def reopened(document):
    stream = BytesIO()
    document.save(stream)
    stream.seek(0)
    saved = Document(stream)
    assert inspect_document_issues(saved) == []
    return saved


@pytest.mark.parametrize("digits", ["9", "009", "0"])
def test_missing_only_keeps_written_marker_and_rejects_strict(digits):
    source = f"text[^{digits}]"
    model = MarkdownParser().parse(source)
    message = f"Undefined footnote: {int(digits)}"
    assert model.warnings == [message]
    renderer = IBDocumentRenderer()
    doc = reopened(renderer.render(model))
    assert renderer.errors == [message]
    assert not doc.element.xpath(".//w:footnoteReference")
    assert all(rel.reltype != RT.FOOTNOTES for rel in doc.part.rels.values())
    paragraph = next(p for p in doc.paragraphs if p.text == source)
    assert not paragraph.runs[-1].font.superscript
    with pytest.raises(StrictValidationError, match=message):
        IBDocumentRenderer(options=RenderOptions(strict=True)).render(model)


def test_mixed_table_and_inline_marks_count_only_defined_notes():
    model = MarkdownParser().parse(
        "**Text**[^9] and first[^4].\n\n"
        "| Name | Amount |\n|---|---:|\n| Again[^9] | 100[^4] |\n\n"
        "Legacy^4^ and `[^8]`.\n\n[^4]: Defined."
    )
    renderer = IBDocumentRenderer(
        options=RenderOptions(include_cover=False, include_toc=False, include_disclaimer=False)
    )
    doc = reopened(renderer.render(model))
    assert renderer.errors == ["Undefined footnote: 9"]
    assert any("Text[^9]" in p.text for p in doc.paragraphs)
    assert any("[^8]" in p.text for p in doc.paragraphs)
    assert doc.tables[0].cell(1, 0).text == "Again[^9]"
    assert doc.tables[0].cell(1, 1).text == "1001"
    assert doc.element.xpath(".//w:footnoteReference/@w:id") == ["4"]
    fields = doc.element.xpath(".//w:instrText/text()")
    assert [s.strip() for s in fields if "NOTEREF" in s] == ["NOTEREF _Ref_fn_1 \\f \\h"] * 2


def test_unscanned_runs_report_once_and_keep_strict_rejection():
    model = MarkdownParser(profile="plain").parse("")
    mark = TextRun("", footnote_id=7)
    model.elements = [Element(ElementType.PARAGRAPH, Paragraph("marks", [mark, mark]))]
    renderer = IBDocumentRenderer()
    doc = reopened(renderer.render(model))
    assert renderer.errors == ["Undefined footnote: 7"]
    assert doc.paragraphs[0].text == "[^7][^7]"
    with pytest.raises(StrictValidationError, match="Undefined footnote: 7"):
        IBDocumentRenderer(options=RenderOptions(strict=True)).render(model)
