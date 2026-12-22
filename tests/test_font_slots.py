"""Every font slot of every run names a font of the render's style, never the theme.

Word picks a run's font per slot (`ascii`, `hAnsi`, `eastAsia`, `cs`) from the
run, its character style, its paragraph style, its table style and the document
defaults, in that order. A slot left to a theme attribute takes the template
theme's Cambria or, for Hangul, a face Word chooses by `w:themeFontLang`
(`ja-JP`), and a Latin font named in the East Asian slot has no Hangul, so
Word draws Batang or whatever the reader's machine holds (Word for Mac 16.114,
2026-12-20).

The measure here reads the saved package with lxml alone and follows that
order itself; it calls none of the engine's font code. The Korean fonts it
expects are the render's own style values (`document_profiles.load_style`),
not names read back from the document: `KOREAN_FONT`, and `COVER_FONT` and
`TOC_FONT`, which the cover and the contents set in every slot.
"""

import re
import struct
import zipfile
import zlib
from collections.abc import Iterator
from pathlib import Path

import pytest
from lxml import etree

from document_profiles import RenderOptions, load_style, resolve_options
from md_parser import parse_markdown_file
from md_to_word import IBReportConverter
from scripts.sample_corpus import PROJECT_ROOT, SampleCase, render_corpus, sample_cases

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
SLOTS = {
    "ascii": "asciiTheme",
    "hAnsi": "hAnsiTheme",
    "eastAsia": "eastAsiaTheme",
    "cs": "cstheme",
}
STYLE_REFERENCES = {"pStyle": "paragraph", "rStyle": "character", "tblStyle": "table"}
_TEXT_PART = re.compile(r"word/(document|footnotes|endnotes|header\d*|footer\d*)\.xml")
_HANGUL = re.compile("[\u1100-\u11ff\u3130-\u318f\uac00-\ud7a3]")
_CONTENTS_STYLE = re.compile(r"toc [1-4]", re.IGNORECASE)

CASES = sample_cases()
CASE_IDS = [case.output_relative.with_suffix("").as_posix().replace("/", "--") for case in CASES]


def _value(element, path: str) -> str | None:
    """The `w:val` of the element at a path of local names, if it is there."""
    found = element.find("/".join(W + name for name in path.split("/")))
    return None if found is None else found.get(W + "val")


class SavedFonts:
    """Font slots of one saved DOCX, resolved the way Word resolves them."""

    def __init__(self, path: Path):
        with zipfile.ZipFile(path) as package:
            self.parts = {
                name: etree.fromstring(package.read(name))
                for name in package.namelist()
                if _TEXT_PART.fullmatch(name)
            }
            styles = etree.fromstring(package.read("word/styles.xml"))
        self.styles = {style.get(W + "styleId"): style for style in styles.iter(W + "style")}
        self.default_style = {
            style.get(W + "type"): style.get(W + "styleId")
            for style in self.styles.values()
            if style.get(W + "default") in {"1", "true"}
        }
        self.defaults = styles.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr")
        self.paragraph_defaults = styles.find(f"{W}docDefaults/{W}pPrDefault/{W}pPr")

    def chain(self, style_id: str | None, kind: str) -> Iterator:
        """A style and the styles it is based on, nearest first.

        A style the document does not define reads as the default style of its
        kind, as Word shows it.
        """
        seen: set[str] = set()
        if style_id not in self.styles:
            style_id = self.default_style.get(kind)
        while style_id in self.styles and style_id not in seen:
            seen.add(style_id)
            yield self.styles[style_id]
            style_id = _value(self.styles[style_id], "basedOn")

    def run_levels(self, properties, paragraph) -> Iterator:
        """Every `w:rPr` that can format a run, nearest first.

        Args:
            properties: The run's own `w:rPr` (or a paragraph mark's), or None.
            paragraph: The `w:p` that holds it.
        """
        if properties is not None:
            yield properties
            for style in self.chain(_value(properties, "rStyle"), "none"):
                yield from style.findall(W + "rPr")
        for style in self.chain(_value(paragraph, "pPr/pStyle"), "paragraph"):
            yield from style.findall(W + "rPr")
        table = next(paragraph.iterancestors(W + "tbl"), None)
        if table is not None:
            for style in self.chain(_value(table, "tblPr/tblStyle"), "table"):
                yield from style.findall(W + "rPr")
                # Conditional formats (first row, banding) may apply to any cell.
                yield from style.findall(f"{W}tblStylePr/{W}rPr")
        if self.defaults is not None:
            yield self.defaults

    def slots(self, properties, paragraph) -> dict[str, tuple[str | None, str | None]]:
        """Each slot's (font name, theme attribute value) at the level that decides it."""
        resolved: dict[str, tuple[str | None, str | None]] = {}
        levels = list(self.run_levels(properties, paragraph))
        for slot, theme in SLOTS.items():
            resolved[slot] = (None, None)
            for level in levels:
                fonts = level.find(W + "rFonts")
                if fonts is None:
                    continue
                # A theme attribute wins over the name written beside it.
                if fonts.get(W + theme) is not None:
                    resolved[slot] = (None, fonts.get(W + theme))
                    break
                if fonts.get(W + slot):
                    resolved[slot] = (fonts.get(W + slot), None)
                    break
        return resolved

    def run_property(self, properties, paragraph, name: str):
        """The nearest `w:rPr` child of that name, or None."""
        for level in self.run_levels(properties, paragraph):
            found = level.find(W + name)
            if found is not None:
                return found
        return None

    def spacing(self, paragraph, attribute: str) -> str | None:
        """A paragraph's `w:spacing` attribute from itself, its style or the defaults."""
        levels = [paragraph.find(W + "pPr")]
        levels += [
            style.find(W + "pPr")
            for style in self.chain(_value(paragraph, "pPr/pStyle"), "paragraph")
        ]
        levels.append(self.paragraph_defaults)
        for level in levels:
            spacing = None if level is None else level.find(W + "spacing")
            if spacing is not None and spacing.get(W + attribute) is not None:
                return spacing.get(W + attribute)
        return None

    def units(self) -> Iterator[tuple[str, str, object, object]]:
        """Every run and paragraph mark: (part, shown text, its `w:rPr`, its paragraph)."""
        for name, root in self.parts.items():
            for paragraph in root.iter(W + "p"):
                yield name, "", paragraph.find(f"{W}pPr/{W}rPr"), paragraph
            for run in root.iter(W + "r"):
                paragraph = next(run.iterancestors(W + "p"), None)
                if paragraph is None:
                    continue
                text = "".join(node.text or "" for node in run.iter(W + "t"))
                yield name, text, run.find(W + "rPr"), paragraph

    def runs(self, text: str, part: str = "word/document.xml") -> list[tuple[object, object]]:
        """(`w:rPr`, paragraph) of the runs of a part whose shown text holds `text`."""
        return [
            (properties, paragraph)
            for name, shown, properties, paragraph in self.units()
            if name == part and text in shown
        ]


def unnamed_slots(fonts: SavedFonts) -> list[str]:
    """(a) Slots of runs and paragraph marks that no font name decides."""
    failures = []
    for part, text, properties, paragraph in fonts.units():
        for slot, (name, theme) in fonts.slots(properties, paragraph).items():
            if name is None:
                failures.append(f"{part}: {text[:30]!r} {slot} -> {theme or 'nothing'}")
    return failures


def foreign_hangul(fonts: SavedFonts, korean_fonts: set[str]) -> list[str]:
    """(b) Runs showing Hangul whose East Asian slot is none of the style's Korean fonts."""
    failures = []
    for part, text, properties, paragraph in fonts.units():
        if not _HANGUL.search(text):
            continue
        name, theme = fonts.slots(properties, paragraph)["eastAsia"]
        if name not in korean_fonts:
            failures.append(f"{part}: {text[:30]!r} eastAsia -> {name or theme or 'nothing'}")
    return failures


def undefined_styles(fonts: SavedFonts) -> list[str]:
    """(c) Styles a part names that `styles.xml` does not define."""
    failures = set()
    for part, root in fonts.parts.items():
        for tag in STYLE_REFERENCES:
            for reference in root.iter(W + tag):
                if reference.get(W + "val") not in fonts.styles:
                    failures.add(f"{part}: {tag} {reference.get(W + 'val')}")
    return sorted(failures)


def contents_style_problems(fonts: SavedFonts) -> list[str]:
    """(d) Contents styles that are not the built-in ones Word writes entries in."""
    failures = []
    names = {_value(style, "name"): style for style in fonts.styles.values()}
    for name, style in names.items():
        custom = style.get(W + "customStyle") in {"1", "true", "on"}
        if name and _CONTENTS_STYLE.fullmatch(name) and custom:
            failures.append(f"custom style named {name!r}")
    has_contents = any(
        (code.text or "").split()[:1] == ["TOC"]
        for root in fonts.parts.values()
        for code in root.iter(W + "instrText")
    )
    if has_contents:
        for level in range(1, 5):
            style = names.get(f"toc {level}")
            if style is None or style.get(W + "styleId") != f"TOC{level}":
                failures.append(f"no built-in style 'toc {level}' with the ID TOC{level}")
    return failures


def korean_fonts_of(case: SampleCase) -> set[str]:
    """The Korean fonts the case's own profile and theme name."""
    model = parse_markdown_file(
        str(PROJECT_ROOT / case.source),
        profile=case.options.profile,
        asset_roots=case.options.asset_roots,
    )
    resolved = resolve_options(model.metadata, case.options)
    style = load_style(resolved.profile, resolved.theme)
    return {style.KOREAN_FONT, style.COVER_FONT, style.TOC_FONT}


@pytest.fixture(scope="module")
def corpus(tmp_path_factory: pytest.TempPathFactory) -> dict[SampleCase, SavedFonts]:
    """One strict rendering of every corpus case, read once."""
    outputs = render_corpus(tmp_path_factory.mktemp("font-slots") / "rendered")
    return {case: SavedFonts(output) for case, output in zip(CASES, outputs, strict=True)}


@pytest.mark.parametrize("case", CASES, ids=CASE_IDS)
def test_every_slot_is_named_without_the_theme(case, corpus):
    assert unnamed_slots(corpus[case]) == []


@pytest.mark.parametrize("case", CASES, ids=CASE_IDS)
def test_hangul_is_drawn_in_the_styles_korean_font(case, corpus):
    assert foreign_hangul(corpus[case], korean_fonts_of(case)) == []


@pytest.mark.parametrize("case", CASES, ids=CASE_IDS)
def test_every_style_a_part_names_is_defined(case, corpus):
    assert undefined_styles(corpus[case]) == []


@pytest.mark.parametrize("case", CASES, ids=CASE_IDS)
def test_contents_styles_are_words_built_in_ones(case, corpus):
    assert contents_style_problems(corpus[case]) == []


# ═══════════════════════════════════════════════════════════════════════════════
# THE FOUR CAUSES, WITH FONTS NO TEMPLATE NAMES
# ═══════════════════════════════════════════════════════════════════════════════

THEME = (
    "HEADING_FONT: Slot Heading\nBODY_FONT: Slot Body\nKOREAN_FONT: Slot Korean\n"
    "COVER_FONT: Slot Cover\nTOC_FONT: Slot Contents\n"
)
KOREAN_FONTS = {"Slot Korean", "Slot Cover", "Slot Contents"}


def _png_chunk(kind: bytes, data: bytes) -> bytes:
    return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))


# One grey pixel.
PIXEL = (
    b"\x89PNG\r\n\x1a\n"
    + _png_chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 0, 0, 0, 0))
    + _png_chunk(b"IDAT", zlib.compress(b"\x00\x80"))
    + _png_chunk(b"IEND", b"")
)
PROFILE_FRONTMATTER = {
    "ib-report": "company: 가나다은행\n",
    "ib-memo": "company: 가나다은행\n",
    "office-letter": "recipients:\n  - 가상 수신처\nsender:\n  organization: 주식회사 예시\n",
    "term-sheet": "prepared_by: 예시증권\ndisclaimer: 시험용 가상 자료입니다.\n",
}
BODY = (
    "## 1. 개요\n\n"
    "본문은 각주를 가리킨다[^1].\n\n"
    "> **Key Insight:** 상자 본문이다.\n\n"
    "![가상 구조도](figure.png){#fig-structure}\n\n"
    "[^1]: 가상 각주다.\n"
)


def convert(tmp_path: Path, profile: str, body: str = BODY) -> SavedFonts:
    """Convert a themed Markdown file through the normal strict path."""
    theme = tmp_path / "theme.yaml"
    theme.write_text(THEME, encoding="utf-8")
    (tmp_path / "figure.png").write_bytes(PIXEL)
    source = tmp_path / "doc.md"
    front = f'---\nprofile: {profile}\ntitle: 글꼴 검증\ndate: "2026-12-20"\n'
    source.write_text(
        front + PROFILE_FRONTMATTER.get(profile, "") + "---\n\n" + body, encoding="utf-8"
    )
    options = RenderOptions(strict=True, theme=str(theme))
    output = IBReportConverter(
        str(source), str(tmp_path / "doc.docx"), render_options=options
    ).convert()
    return SavedFonts(Path(output))


def named(fonts: SavedFonts, properties, paragraph) -> dict[str, str | None]:
    """The Latin and East Asian font names of one run."""
    slots = fonts.slots(properties, paragraph)
    return {slot: slots[slot][0] for slot in ("ascii", "hAnsi", "eastAsia")}


def fonts_of(latin: str) -> dict[str, str]:
    return {"ascii": latin, "hAnsi": latin, "eastAsia": "Slot Korean"}


@pytest.fixture(scope="module")
def report(tmp_path_factory: pytest.TempPathFactory) -> SavedFonts:
    return convert(tmp_path_factory.mktemp("font-slots-report"), "ib-report")


@pytest.mark.parametrize(
    "profile",
    [
        "ib-report",
        "ib-memo",
        "plain",
        "office-letter",
        "business-report",
        "meeting-minutes",
        "term-sheet",
    ],
)
def test_document_defaults_name_the_styles_fonts(profile, tmp_path):
    fonts = convert(tmp_path, profile, "## 1. 개요\n\n본문이다.\n")
    defaults = fonts.defaults.find(W + "rFonts")
    assert dict(defaults.attrib) == {
        W + "ascii": "Slot Body",
        W + "hAnsi": "Slot Body",
        W + "eastAsia": "Slot Korean",
        W + "cs": "Slot Body",
    }
    assert unnamed_slots(fonts) == []
    assert foreign_hangul(fonts, KOREAN_FONTS) == []


def test_a_themed_report_keeps_every_rule(report):
    assert unnamed_slots(report) == []
    assert foreign_hangul(report, KOREAN_FONTS) == []
    assert undefined_styles(report) == []
    assert contents_style_problems(report) == []


def test_cover_and_contents_text_is_in_its_own_font_in_every_slot(report):
    cover_title, *_ = report.runs("글꼴 검증")
    contents_title, *_ = report.runs("TABLE OF CONTENTS")
    contents_entry, heading = report.runs("1. 개요")
    assert set(named(report, *cover_title).values()) == {"Slot Cover"}
    assert set(named(report, *contents_title).values()) == {"Slot Contents"}
    assert set(named(report, *contents_entry).values()) == {"Slot Contents"}
    assert named(report, *heading) == fonts_of("Slot Heading")


def test_header_company_name_is_in_the_korean_font(report):
    header = next(name for name in report.parts if name.startswith("word/header"))
    (company,) = report.runs("가나다은행", header)
    assert named(report, *company) == fonts_of("Slot Heading")


def test_disclaimer_text_and_copyright_line_name_their_fonts(report):
    (title,) = report.runs("자료 이용 시 유의사항")
    (text,) = report.runs("자료의 기준일과 출처를 확인하고")
    (copyright_line,) = report.runs("All rights reserved.")
    assert named(report, *title) == fonts_of("Slot Heading")
    assert named(report, *text) == fonts_of("Slot Body")
    assert named(report, *copyright_line) == fonts_of("Slot Body")


def test_figure_caption_number_is_in_the_documents_fonts(report):
    (_, caption) = next(iter(report.runs("가상 구조도")))
    runs = [
        (shown, properties)
        for _, shown, properties, paragraph in report.units()
        if paragraph is caption and shown
    ]
    assert [shown for shown, _ in runs] == ["그림 ", "1", ". ", "가상 구조도"]
    for _, properties in runs:
        assert named(report, properties, caption) == fonts_of("Slot Body")


def test_callout_label_is_in_the_documents_fonts(report):
    (label,) = report.runs("KEY INSIGHT")
    assert named(report, *label) == fonts_of("Slot Body")


@pytest.mark.parametrize("profile, half_points", [("ib-report", "18"), ("term-sheet", "16")])
def test_a_footnote_is_small_and_single_spaced_with_a_raised_number(profile, half_points, tmp_path):
    fonts = convert(
        tmp_path, profile, "## 1. 개요\n\n본문은 각주를 가리킨다[^1].\n\n[^1]: 가상 각주다.\n"
    )
    part = "word/footnotes.xml"
    ((properties, paragraph),) = fonts.runs("가상 각주다.", part)
    assert named(fonts, properties, paragraph) == fonts_of("Slot Body")
    assert fonts.run_property(properties, paragraph, "sz").get(W + "val") == half_points
    assert fonts.spacing(paragraph, "after") == "0"
    assert (fonts.spacing(paragraph, "line"), fonts.spacing(paragraph, "lineRule")) == (
        "240",
        "auto",
    )
    marks = [
        (run.find(W + "rPr"), next(run.iterancestors(W + "p")))
        for name in (part, "word/document.xml")
        for tag in ("footnoteRef", "footnoteReference")
        for run in fonts.parts[name].iter(W + "r")
        if run.find(W + tag) is not None
    ]
    assert len(marks) == 2
    for mark in marks:
        assert fonts.run_property(*mark, "vertAlign").get(W + "val") == "superscript"
    for style_id, name in (
        ("FootnoteText", "footnote text"),
        ("FootnoteReference", "footnote reference"),
    ):
        assert _value(fonts.styles[style_id], "name") == name
        assert fonts.styles[style_id].get(W + "customStyle") is None


def test_contents_styles_keep_their_design_under_words_names(report):
    indents = []
    for level in range(1, 5):
        style = report.styles[f"TOC{level}"]
        assert _value(style, "name") == f"toc {level}"
        assert style.get(W + "customStyle") is None
        fonts = style.find(f"{W}rPr/{W}rFonts")
        assert dict(fonts.attrib) == {
            W + slot: "Slot Contents" for slot in ("ascii", "hAnsi", "eastAsia")
        }
        indent = style.find(f"{W}pPr/{W}ind")
        indents.append(None if indent is None else indent.get(W + "left"))
    assert indents == ["0", "288", "576", "864"]
    assert [_value(report.styles[f"TOC{level}"], "rPr/sz") for level in range(1, 5)] == [
        "21",
        "20",
        "18",
        "18",
    ]
