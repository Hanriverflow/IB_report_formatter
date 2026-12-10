"""The fonts a rendered document names (hangeul-gosu H15); fictional data only.

A recipient's computer replaces a font it does not have. `fonts_used` in the
runner's result lists the fonts the document names: by its runs, and by the
document defaults, styles in use and numbering levels. It never changes `ok`
or the document.
"""

from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from content_checks import fonts_used
from scripts.agent_render import render_document

FRONT = "---\nprofile: business-report\ntitle: 가상 검토\n---\n\n"
BODY = "# 1. 개요\n\n본문이다.\n\n- 항목 하나\n\n```\nrate = 4.50\n```\n"


def names(document) -> dict[str, tuple[int, int]]:
    return {font["name"]: (font["runs"], font["definitions"]) for font in fonts_used(document)}


def test_the_runner_lists_the_fonts_of_the_render(tmp_path: Path) -> None:
    source = tmp_path / "doc.md"
    source.write_text(FRONT + BODY, encoding="utf-8")
    result = render_document(str(source), str(tmp_path / "render"))
    assert result["ok"] is True and result["content_check_errors"] == []
    listed = {font["name"]: font for font in result["fonts_used"]}
    # The body font by runs and styles, the code panel's font by its runs.
    assert listed["Malgun Gothic"]["runs"] > 0 and listed["Malgun Gothic"]["definitions"] > 0
    assert listed["Consolas"]["runs"] > 0
    assert all(set(font) == {"name", "runs", "definitions"} for font in result["fonts_used"])
    order = [(-font["runs"], -font["definitions"], font["name"]) for font in result["fonts_used"]]
    assert order == sorted(order)
    assert result["fonts_used"] == fonts_used(Document(result["output"]["path"]))


def test_a_run_font_is_counted_for_every_script_it_names() -> None:
    document = Document()
    run = document.add_paragraph().add_run("가상 글")
    run.font.name = "가상라틴"
    run._r.rPr.rFonts.set(qn("w:eastAsia"), "가상한글")
    document.add_paragraph().add_run("둘째").font.name = "가상라틴"
    listed = names(document)
    assert listed["가상라틴"] == (2, 0) and listed["가상한글"] == (1, 0)


def test_only_styles_in_use_are_counted() -> None:
    document = Document()
    used = document.styles.add_style("가상 본문", 1)
    used.font.name = "쓰인글꼴"
    based = document.styles.add_style("가상 바탕", 1)
    based.font.name = "바탕글꼴"
    used.base_style = based
    unused = document.styles.add_style("안 쓰는 스타일", 1)
    unused.font.name = "안쓰는글꼴"
    document.add_paragraph("글", style="가상 본문")
    listed = names(document)
    assert listed["쓰인글꼴"] == (0, 1) and listed["바탕글꼴"] == (0, 1)
    assert "안쓰는글꼴" not in listed


def test_a_theme_font_is_read_by_the_name_the_theme_gives() -> None:
    document = Document()
    run = document.add_paragraph().add_run("글")
    fonts = OxmlElement("w:rFonts")
    fonts.set(qn("w:asciiTheme"), "majorHAnsi")
    fonts.set(qn("w:eastAsiaTheme"), "majorEastAsia")  # the default theme names none
    run._r.get_or_add_rPr().append(fonts)
    theme = next(
        part for part in document.part.package.parts if str(part.partname).endswith("theme1.xml")
    )
    major = theme.blob.decode("utf-8").split("<a:majorFont>")[1].split('<a:latin typeface="')[1]
    listed = names(document)
    assert listed[major.split('"')[0]][0] == 1
    assert all(name and "Theme" not in name and "major" not in name for name in listed)


def test_headers_notes_and_numbering_are_read(tmp_path: Path) -> None:
    source = tmp_path / "doc.md"
    source.write_text(
        "---\nprofile: business-report\ntitle: 가상 검토\ncompany: 가나다물산\n---\n\n"
        "# 장\n\n글이다.[^1]\n\n- 항목\n\n[^1]: 각주이다.\n",
        encoding="utf-8",
    )
    result = render_document(str(source), str(tmp_path / "render"))
    document = Document(result["output"]["path"])
    before = names(document)
    # A font named only in the header is listed by its run.
    header = document.sections[0].header
    header.paragraphs[0].add_run("머리").font.name = "머리글꼴"
    assert names(document)["머리글꼴"] == (1, 0)
    assert {name: use for name, use in names(document).items() if name != "머리글꼴"} == before


def test_a_document_without_fonts_lists_only_its_defaults() -> None:
    document = Document()
    document.add_paragraph("글")
    assert all(runs == 0 for runs, _ in names(document).values())
    run = document.add_paragraph().add_run("글")
    run.font.size = Pt(10)  # run properties without a font
    assert all(runs == 0 for runs, _ in names(document).values())
