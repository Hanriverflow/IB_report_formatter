"""HTML `<sup>`/`<sub>` written by HWP and Word converters become native runs.

Found on converted term sheets and an investment memorandum: the tags printed
as text in paragraphs, lists and pipe-table cells (HTML table cells already
read them).
"""

from io import BytesIO
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn

from document_model import ElementType
from document_profiles import RenderOptions
from ib_renderer import IBDocumentRenderer
from md_parser import MarkdownParser, TextParser, parse_markdown_file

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
        ("<sup>a[^1]</sup>", "<sup>a1</sup>"),  # the footnote mark shows its number
        # Spaced, attributed or mismatched tags count as nesting: nothing is raised.
        ("<sup><sub >2</sub ></sup>", "<sup><sub >2</sub ></sup>"),
        ('<sub class="x"><sup>2</sup></sub>', '<sub class="x"><sup>2</sup></sub>'),
        ("<sup>one </sub> <sub>two</sub></sup>", "<sup>one </sub> <sub>two</sub></sup>"),
        ("<sup>a <SUP >b</sup> c</sup>", "<sup>a <SUP >b</sup> c</sup>"),
    ],
)
def test_every_other_script_tag_stays_text(source: str, shown: str) -> None:
    runs = TextParser.parse_runs(source)
    assert "".join(run.text for run in runs) == shown
    assert not any((run.superscript or run.subscript) and run.footnote_id is None for run in runs)


def test_a_footnote_mark_inside_a_pair_stays_a_footnote_and_the_tags_stay_text() -> None:
    runs = TextParser.parse_runs("<sup>a[^1]</sup>")
    assert [(run.text, run.superscript, run.footnote_id) for run in runs] == [
        ("<sup>a", False, None),
        ("1", True, 1),
        ("</sup>", False, None),
    ]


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


# ── Review fixes (2026-12-08) ───────────────────────────────────────────────


def _render(source: str, profile: str, *, strict: bool = False, **options) -> Document:
    """Render through the parser and renderer, then reopen the saved document."""
    model = MarkdownParser(profile=profile).parse(source)
    document = IBDocumentRenderer(
        options=RenderOptions(profile=profile, strict=strict, **options)
    ).render(model)
    buffer = BytesIO()
    document.save(buffer)
    return Document(buffer)


def _paragraph_runs(document: Document) -> list[list[tuple[str, str]]]:
    """Every paragraph's runs as (text or `{field code}`, vertical alignment)."""
    paragraphs = []
    for paragraph in document.element.body.iter(qn("w:p")):
        runs = []
        for run in paragraph.iter(qn("w:r")):
            text = "".join(run.xpath("./w:t/text()"))
            code = "".join(run.xpath("./w:instrText/text()")).strip()
            vertical = run.xpath("./w:rPr/w:vertAlign/@w:val")
            if text or code:
                runs.append((text or "{" + code + "}", vertical[0] if vertical else ""))
        if runs:
            paragraphs.append(runs)
    return paragraphs


def _visible(document: Document) -> str:
    return "".join(node.text or "" for node in document.element.body.iter(qn("w:t")))


@pytest.mark.parametrize("exponent", ["9", "²"])
def test_a_script_digit_is_never_read_as_a_legacy_footnote_mark(exponent: str) -> None:
    """`x<sup>9</sup>` stays an exponent; the explicit `[^9]` keeps its one native reference."""
    source = f"x<sup>{exponent}</sup> and an explicit reference[^9].\n\n[^9]: An unrelated note.\n"
    document = _render(source, "ib-memo", strict=True)
    body = document.element.body
    assert len(body.findall(".//" + qn("w:footnoteReference"))) == 1
    assert not any("NOTEREF" in (node.text or "") for node in body.iter(qn("w:instrText")))
    paragraph = next(
        p for p in body.iter(qn("w:p")) if p.findall(".//" + qn("w:footnoteReference"))
    )
    assert "".join(paragraph.xpath(".//w:t/text()")) == f"x{exponent} and an explicit reference."
    runs = list(paragraph.iter(qn("w:r")))
    exponent_at = next(
        i for i, r in enumerate(runs) if "".join(r.xpath("./w:t/text()")) == exponent
    )
    reference_at = next(i for i, r in enumerate(runs) if r.findall(qn("w:footnoteReference")))
    assert runs[exponent_at].xpath("./w:rPr/w:vertAlign/@w:val") == ["superscript"]
    assert exponent_at < reference_at


SCHEDULE = """---
profile: term-sheet
title: Example
prepared_by: Team
disclaimer: Sample.
tables:
  - type: financial
    schedule:
      repayment: 2
      balance: 3
      principal: 102
---

## Schedule

| Period | Repayment | Balance |
|---|---|---|
| 1 | 10<sup>2</sup> | 0 |
"""


def test_a_scripted_schedule_amount_is_not_read_as_its_digits() -> None:
    """`10<sup>2</sup>` shows `10²`; the schedule check must not read it as 102."""
    with pytest.raises(ValueError, match=r"cannot read the repayment '10<sup>2</sup>'"):
        _render(SCHEDULE, "term-sheet", strict=True)
    shown = _paragraph_runs(_render(SCHEDULE, "term-sheet"))
    assert [("10", ""), ("2", "superscript")] in shown


NUMBERED_TABLE = "\n\n| A | B |\n|---|---|\n| 1 | 2 |\n"


@pytest.mark.parametrize(
    ("source", "shown"),
    [
        ("**1. Enter \\<sup>2</sup> literally**\n\nBody.\n", "1. Enter <sup>2</sup> literally"),
        (
            '---\nterms:\n  x: "2"\n---\n\n**1. Enter \\<sup>{{x}}</sup> literally**\n\nBody.\n',
            "1. Enter <sup>2</sup> literally",
        ),
        (
            "---\ntables:\n  - id: tbl-a\n    caption: Sample\n---\n\n"
            "**1. See \\<sup>@tbl-a</sup> literally**" + NUMBERED_TABLE,
            "1. See <sup>@tbl-a</sup> literally",
        ),
        ("## Enter \\<sup>2</sup> literally\n\nBody.\n", "Enter <sup>2</sup> literally"),
    ],
)
def test_an_escaped_tag_stays_text_in_numbered_and_atx_headings(source: str, shown: str) -> None:
    document = _render(
        source, "ib-memo", include_cover=False, include_toc=False, include_disclaimer=False
    )
    heading = next(
        runs for runs in _paragraph_runs(document) if "".join(t for t, _ in runs) == shown
    )
    assert all(vertical == "" for _, vertical in heading)
    assert not any(text.startswith("{") for text, _ in heading)  # no REF field


@pytest.mark.parametrize("key", ["caption", "note"])
def test_a_literal_term_value_stays_text_in_a_table_caption_and_note(key: str) -> None:
    source = (
        f'---\nterms:\n  literal: "<sup>2</sup>"\ntables:\n  - {key}: Label {{{{literal}}}}\n---\n\n'
        "| Item |\n|---|\n| A |\n"
    )
    document = _render(source, "plain", strict=True)
    label = next(
        runs
        for runs in _paragraph_runs(document)
        if "".join(t for t, _ in runs).startswith("Label")
    )
    assert "".join(text for text, _ in label) == "Label <sup>2</sup>"
    assert all(vertical == "" for _, vertical in label)


def test_an_inferred_ib_cover_title_and_subtitle_keep_their_script_runs(tmp_path: Path) -> None:
    path = tmp_path / "scripted-title.md"
    path.write_text("# H<sub>2</sub>O\n\n## Step <sup>1</sup> one\n\n## Body\n\nText.\n", "utf-8")
    document = IBDocumentRenderer().render(parse_markdown_file(str(path)))
    buffer = BytesIO()
    document.save(buffer)
    reopened = Document(buffer)
    shown = _paragraph_runs(reopened)
    assert [("H", ""), ("2", "subscript"), ("O", "")] in shown
    assert [("Step ", ""), ("1", "superscript"), (" one", "")] in shown
    assert not any(tag in _visible(reopened) for tag in ("<sub>", "</sub>", "<sup>", "</sup>"))


def test_an_opening_title_read_from_the_body_keeps_script_runs_and_frontmatter_stays_text() -> None:
    from_body = _paragraph_runs(_render("# H<sub>2</sub>O\n\nText.\n", "business-report"))
    assert [("H", ""), ("2", "subscript"), ("O", "")] in from_body
    written = _paragraph_runs(
        _render("---\ntitle: H<sub>2</sub>O\n---\n\nText.\n", "business-report")
    )
    assert [("H<sub>2</sub>O", "")] in written  # frontmatter values are plain text


def test_the_toc_preview_formats_script_runs_and_shows_the_reference_number(
    tmp_path: Path,
) -> None:
    path = tmp_path / "toc.md"
    path.write_text(
        "---\ntables:\n  - id: tbl-a\n    caption: Sample\n---\n\n"
        "# Report\n\n## H<sub>2</sub>O; see @tbl-a" + NUMBERED_TABLE,
        "utf-8",
    )
    document = IBDocumentRenderer().render(parse_markdown_file(str(path)))
    shown = _paragraph_runs(document)
    preview = [("H", ""), ("2", "subscript"), ("O; see ", ""), ("표 1", "")]
    heading = [
        ("H", ""),
        ("2", "subscript"),
        ("O; see ", ""),
        ("{REF _Ref_tbl_a \\h \\* CHARFORMAT}", ""),
        ("표 1", ""),
    ]
    assert preview in shown and heading in shown
    assert shown.index(preview) < shown.index(heading)
