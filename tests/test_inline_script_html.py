"""HTML `<sup>`/`<sub>` written by HWP and Word converters become native runs.

Found on converted term sheets and an investment memorandum: the tags printed
as text in paragraphs, lists and pipe-table cells (HTML table cells already
read them).
"""

from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn

from document_model import ElementType
from document_profiles import RenderOptions
from ib_renderer import IBDocumentRenderer
from md_parser import MarkdownParser, TextParser

PARSERS = [TextParser.parse_runs, TextParser.parse_runs_plain]


def _formatting(runs) -> list[tuple[str, bool, bool, bool, bool]]:
    return [(run.text, run.bold, run.italic, run.superscript, run.subscript) for run in runs]


@pytest.mark.parametrize("parse", PARSERS)
@pytest.mark.parametrize(
    ("source", "expected"),
    [
        ("CO<sup>2</sup>", [("CO", False, False, False, False), ("2", False, False, True, False)]),
        (
            "H<sub>2</sub>O",
            [
                ("H", False, False, False, False),
                ("2", False, False, False, True),
                ("O", False, False, False, False),
            ],
        ),
        ("<SUP>1.5%</Sup>", [("1.5%", False, False, True, False)]),
        (
            "<sup>**bold** _italic_</sup>",
            [
                ("bold", True, False, True, False),
                (" ", False, False, True, False),
                ("italic", False, True, True, False),
            ],
        ),
        (
            "**CO<sub>2</sub>**",
            [("CO", True, False, False, False), ("2", True, False, False, True)],
        ),
        ("_H<sup>+</sup>_", [("H", False, True, False, False), ("+", False, True, True, False)]),
        (
            "a<sup>1</sup> b<sub>2</sub>",
            [
                ("a", False, False, False, False),
                ("1", False, False, True, False),
                (" b", False, False, False, False),
                ("2", False, False, False, True),
            ],
        ),
    ],
)
def test_a_balanced_pair_becomes_a_script_run(parse, source, expected) -> None:
    assert _formatting(parse(source)) == expected


@pytest.mark.parametrize(
    ("source", "shown"),
    [
        ("<sup>unclosed", "<sup>unclosed"),
        ("unpaired</sub>", "unpaired</sub>"),
        ("<sup>mismatched</sub>", "<sup>mismatched</sub>"),
        ('<sup class="wide">attribute</sup>', '<sup class="wide">attribute</sup>'),
        ("<sup >spaced</sup>", "<sup >spaced</sup>"),
        ("<sup><sub>nested</sub></sup>", "<sup><sub>nested</sub></sup>"),
        ("<sup></sup>", "<sup></sup>"),
        (r"\<sup>escaped</sup>", "<sup>escaped</sup>"),
        ("<sup>a[^1]</sup>", None),
    ],
)
def test_every_other_script_tag_stays_text(source: str, shown: str | None) -> None:
    runs = TextParser.parse_runs(source)
    if shown is not None:
        assert "".join(run.text for run in runs) == shown
    assert not any((run.superscript or run.subscript) and run.footnote_id is None for run in runs)


def test_code_link_destinations_images_and_math_hold_no_pair() -> None:
    code = TextParser.parse_runs("`<sup>code</sup>`")
    assert [(run.text, run.code, run.superscript) for run in code] == [
        ("<sup>code</sup>", True, False)
    ]

    link = TextParser.parse_runs("[ref<sup>1</sup>](https://example.test/<sup>path</sup>.pdf)")
    assert [(run.text, run.superscript) for run in link] == [("ref", False), ("1", True)]
    assert {run.hyperlink for run in link} == {"https://example.test/<sup>path</sup>.pdf"}

    math = TextParser.parse_runs("$x^2$ then <sub>index</sub>")
    assert [(run.text, run.is_latex, run.subscript) for run in math] == [
        ("x^2", True, False),
        (" then ", False, False),
        ("index", False, True),
    ]


@pytest.mark.parametrize(
    "source",
    ["1 < 2 > 0", "**굵게** _기울임_ ^위^ ~아래~", "a <b>bold</b> tag", "<sup>a</sub>", "x</sup>"],
)
def test_text_without_a_pair_is_left_alone(source: str) -> None:
    """No token is made, so such text goes through the earlier parse unchanged."""
    assert TextParser._protect_html_scripts(source) == (source, {})


def _run_properties(path: Path) -> dict[str, tuple[str, bool]]:
    document = Document(str(path))
    found: dict[str, tuple[str, bool]] = {}
    for node in document.element.body.iter(qn("w:r")):
        text = "".join(node.xpath("./w:t/text()"))
        if text:
            vertical = node.xpath("./w:rPr/w:vertAlign/@w:val")
            bold = node.xpath("./w:rPr/w:b/@w:val")
            found[text] = (
                vertical[0] if vertical else "",
                bool(node.xpath("./w:rPr/w:b")) and (not bold or bold[0] not in {"0", "false"}),
            )
    return found


def test_pairs_render_natively_in_headings_paragraphs_lists_and_pipe_cells(
    tmp_path: Path,
) -> None:
    source = (
        "## Heading <sup>head</sup>\n\n"
        "Paragraph <sup>para</sup> and <sub>index</sub>; "
        "**bold <sup>inside</sup>** and <sup>**outer**</sup>.\n\n"
        "- List <sup>item</sup>\n\n"
        "| Item | Formula |\n|---|---|\n| Water | H<sub>water</sub>O |\n"
    )
    model = MarkdownParser(profile="plain").parse(source)
    kinds = {element.element_type for element in model.elements}
    assert {ElementType.HEADING_2, ElementType.PARAGRAPH, ElementType.TABLE} <= kinds
    document = IBDocumentRenderer(
        options=RenderOptions(
            profile="plain",
            strict=True,
            include_cover=False,
            include_toc=False,
            include_disclaimer=False,
        )
    ).render(model)
    output = tmp_path / "inline-script.docx"
    document.save(str(output))

    found = _run_properties(output)
    assert found["head"][0] == "superscript"
    assert found["para"][0] == "superscript"
    assert found["index"][0] == "subscript"
    assert found["inside"] == ("superscript", True)
    assert found["outer"] == ("superscript", True)
    assert found["item"][0] == "superscript"
    assert found["water"][0] == "subscript"
    visible = "".join(
        node.text or "" for node in Document(str(output)).element.body.iter(qn("w:t"))
    )
    assert not any(tag in visible for tag in ("<sup>", "</sup>", "<sub>", "</sub>"))
