"""A declared `{{key}}` shown where term values are not applied is reported."""

import io
import re
import zipfile
from pathlib import Path

import pytest

from document_model import DocumentMetadata, DocumentModel, Element, ElementType, Paragraph
from document_profiles import PROFILES, RenderOptions
from ib_renderer import IBDocumentRenderer
from input_safety import StrictValidationError
from md_parser import MarkdownParser, parse_markdown_file
from tests.snapshot_helpers import XMLNormalizer
from tests.test_captions_crossrefs import LIST_KEYS, METADATA_KEYS, SENDER_KEYS, render

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
NOT_APPLIED = "is shown as written: term values are not applied there"

COVER = """---
profile: ib-report
title: 가상 보고서
company: 가상증권㈜
subject_company: "{{target}}"
analyst: 가상팀
recipient: "{{committee}} 귀중"
date: "2026-12-18"
terms:
  target: "가상정밀부품㈜"
  committee: "가상위원회"
---
## 1. 본문

대상회사는 {{target}}이다.
"""

CHART = """---
profile: ib-report
title: 가상 보고서
company: 가상증권㈜
charts: CHARTS
layout: {cover: false, toc: false, disclaimer: false}
TERMS
tables:
  - caption: "선순위 {{senior}}의 상환"
    unit: 억원
    source: "약정금액 {{senior}} 기준"
---
# 1. 잔액

| 구분 | 금액 |
|---|---|
| 인출 | 1,200 |

```chart
chart_type: bar
title: "선순위 {{senior}}의 잔액 추이"
subtitle: "약정금액 {{senior}}"
labels: [인출, 12개월]
series:
  - name: 잔액
    values: [1300, 1140]
note: "{{senior}} 기준"
source: "가상 자료 {{ senior }}"
```
"""
DECLARED = 'terms:\n  senior: "1,200억원"'


def _write(tmp_path: Path, source: str) -> Path:
    path = tmp_path / "report.md"
    path.write_text(source, encoding="utf-8")
    return path


def _chart(charts: bool = True, terms: str = DECLARED) -> str:
    return CHART.replace("CHARTS", str(charts).lower()).replace("TERMS\n", terms + "\n")


def _parts(document) -> dict[str, str]:
    """The saved document's Word parts, without the values that differ between runs."""
    buffer = io.BytesIO()
    document.save(buffer)
    with zipfile.ZipFile(buffer) as archive:
        return {
            name: XMLNormalizer.normalize(archive.read(name), name)
            for name in archive.namelist()
            if name.startswith("word/") and name.endswith(".xml")
        }


def _shown(document) -> str:
    """Every shown character of the saved document's Word parts."""
    return "".join(_parts(document).values())


def _reported(errors: list[str]) -> list[str]:
    return [error for error in errors if NOT_APPLIED in error]


# ═══════════════════════════════════════════════════════════════════════════════
# FRONTMATTER VALUES
# ═══════════════════════════════════════════════════════════════════════════════


def test_a_declared_term_on_the_cover_is_rejected_in_strict_mode(tmp_path: Path) -> None:
    path = _write(tmp_path, COVER)
    with pytest.raises(StrictValidationError) as rejection:
        render(path)
    message = str(rejection.value)
    assert "{{target}} in the frontmatter subject_company " + NOT_APPLIED in message
    assert "{{committee}} in the frontmatter recipient " + NOT_APPLIED in message


def test_a_declared_term_on_the_cover_renders_as_before_with_the_diagnostic(
    tmp_path: Path,
) -> None:
    document, errors = render(_write(tmp_path, COVER), strict=False)
    assert _reported(errors) == [
        "Term reference {{target}} in the frontmatter subject_company " + NOT_APPLIED,
        "Term reference {{committee}} in the frontmatter recipient " + NOT_APPLIED,
    ]
    assert errors == _reported(errors)
    cells = [cell.text for table in document.tables for row in table.rows for cell in row.cells]
    assert "{{target}}" in cells and "{{committee}} 귀중" in cells
    # The body, where values apply, shows the value.
    assert "가상정밀부품㈜" in _shown(document)


def _metadata_front(profile: str) -> tuple[str, dict[str, str]]:
    """Frontmatter with a distinct declared `{{k…}}` in every value; value key -> term key."""
    keys: dict[str, str] = {}
    lines = [f"profile: {profile}", 'title: "Title {{ktitle}}"']
    for index, key in enumerate(METADATA_KEYS):
        keys[key] = f"k{index}"
        lines.append(f'{key}: "v {{{{k{index}}}}}"')
    lines.append("sender:")
    for index, key in enumerate(SENDER_KEYS):
        keys["sender." + key] = f"s{index}"
        lines.append(f'  {key}: "v {{{{s{index}}}}}"')
    for index, key in enumerate(LIST_KEYS):
        keys[key] = f"l{index}"
        lines.append(f'{key}:\n  - "v {{{{l{index}}}}}"')
    lines += ['prepared_by: "House {{kp}}"', 'disclaimer: "Test {{kd}} only."']
    keys["prepared_by"], keys["disclaimer"] = "kp", "kd"
    lines.append("terms:")
    lines += [f'  {term}: "VALUE-{term}"' for term in ["ktitle", *keys.values()]]
    return "---\n" + "\n".join(lines) + "\n---\n\n# Title {{ktitle}}\n\nbody\n", keys


@pytest.mark.parametrize("profile", sorted(PROFILES))
def test_declared_terms_are_reported_exactly_where_they_are_shown_as_written(
    tmp_path: Path, profile: str
) -> None:
    source, keys = _metadata_front(profile)
    path = _write(tmp_path, source)
    document, errors = render(path, strict=False)
    shown = _shown(document)
    reported = {
        key
        for key, term in keys.items()
        if any(f"{{{{{term}}}}} in the " in error for error in _reported(errors))
    }
    # Letter case is ignored: the cover shows `report_type` in capitals.
    printed = {
        key
        for key, term in keys.items()
        if re.search(re.escape("{{" + term + "}}"), shown, re.IGNORECASE)
    }
    assert reported == printed
    assert printed
    # The title, subtitle and date take their values and are never reported.
    assert "VALUE-ktitle" in shown and "{{ktitle}}" not in shown
    assert not {"subtitle", "date"} & reported
    with pytest.raises(StrictValidationError, match="term values are not applied there"):
        render(path)


def test_an_undeclared_key_in_a_shown_value_reports_nothing(tmp_path: Path) -> None:
    source = COVER.replace('{{target}}"', '{{nope}}"').replace("{{committee}}", "{{ nope }}")
    document, errors = render(_write(tmp_path, source), strict=False)
    assert errors == []
    assert "{{nope}}" in _shown(document)
    # Without `terms:` braces are ordinary text everywhere.
    plain = '---\nprofile: ib-report\ntitle: 가상\nsubject_company: "{{target}}"\n---\nbody\n'
    assert render(_write(tmp_path, plain))[1] == []


def test_a_model_built_by_hand_without_terms_reports_nothing() -> None:
    metadata = DocumentMetadata(title="가상 보고서", profile="ib-report", company="{{target}}")
    metadata.extra["subject_company"] = "{{target}}"
    body = Element(ElementType.PARAGRAPH, Paragraph(text="body"))
    renderer = IBDocumentRenderer(options=RenderOptions(strict=True))
    renderer.render(DocumentModel(metadata=metadata, elements=[body]))
    assert renderer.errors == []


# ═══════════════════════════════════════════════════════════════════════════════
# CHART TEXTS
# ═══════════════════════════════════════════════════════════════════════════════

CHART_REPORTS = [
    "Term reference {{senior}} in the chart title " + NOT_APPLIED,
    "Term reference {{senior}} in the chart subtitle " + NOT_APPLIED,
    "Term reference {{senior}} in the chart note " + NOT_APPLIED,
    "Term reference {{senior}} in the chart source " + NOT_APPLIED,
]


def test_a_declared_term_in_a_drawn_chart_is_rejected_in_strict_mode(tmp_path: Path) -> None:
    with pytest.raises(StrictValidationError) as rejection:
        render(_write(tmp_path, _chart()))
    for report in CHART_REPORTS:
        assert report in str(rejection.value)


@pytest.mark.parametrize("style", ["standard", "classic"])
def test_a_declared_term_in_a_drawn_chart_renders_as_before_with_the_diagnostic(
    tmp_path: Path, style: str
) -> None:
    source = _chart().replace("charts: true", f"charts: true\nchart_style: {style}")
    document, errors = render(_write(tmp_path, source), strict=False)
    assert errors == CHART_REPORTS
    texts = [paragraph.text for paragraph in document.paragraphs]
    # Table texts take the value; the chart's texts are written as given.
    assert "선순위 1,200억원의 상환" in texts
    assert "선순위 {{senior}}의 잔액 추이" in texts
    assert "약정금액 {{senior}}" in texts


def test_an_undeclared_key_in_a_drawn_chart_reports_nothing(tmp_path: Path) -> None:
    source = _chart(terms='terms:\n  other: "값"').replace("{{senior}}의 상환", "상환")
    source = source.replace("약정금액 {{senior}} 기준", "약정금액 기준")
    document, errors = render(_write(tmp_path, source))
    assert errors == []
    assert "선순위 {{senior}}의 잔액 추이" in [p.text for p in document.paragraphs]


def test_a_chart_block_with_charts_off_reports_nothing_and_is_a_code_block(
    tmp_path: Path,
) -> None:
    declared = _chart(charts=False).replace('"선순위 {{senior}}의 상환"', "상환")
    declared = declared.replace('"약정금액 {{senior}} 기준"', "기준")
    document, errors = render(_write(tmp_path, declared))
    assert errors == []
    # The same block in a document that declares no terms: braces are text there.
    undeclared, plain_errors = render(_write(tmp_path, declared.replace(DECLARED + "\n", "")))
    assert plain_errors == []
    assert _parts(document) == _parts(undeclared)
    assert 'title: "선순위 {{senior}}의 잔액 추이"' in "".join(
        node.text or "" for node in document.element.body.iter(f"{W}t")
    )


def test_charts_turned_off_by_the_caller_report_nothing(tmp_path: Path) -> None:
    path = _write(tmp_path, _chart())
    model = parse_markdown_file(str(path), charts=False)
    renderer = IBDocumentRenderer(options=RenderOptions(strict=True, charts=False))
    renderer.render(model)
    assert renderer.errors == []
    # A chart that is not drawn for a specification error keeps its own rule only.
    broken = MarkdownParser(profile="ib-report").parse(
        '---\ncharts: true\nterms:\n  senior: "값"\n---\n'
        '```chart\nchart_type: nothing\ntitle: "{{senior}}"\n```\n'
    )
    renderer = IBDocumentRenderer(options=RenderOptions(profile="ib-report", strict=False))
    renderer.render(broken)
    assert renderer.errors and _reported(renderer.errors) == []


def test_term_sheet_texts_are_read_as_the_inline_markdown_they_are(tmp_path: Path) -> None:
    source, _ = _metadata_front("term-sheet")
    source = source.replace("Test {{kd}} only.", "Test \\\\{{kd}} and `{{kd}}` only.")
    document, errors = render(_write(tmp_path, source), strict=False)
    reported = _reported(errors)
    assert any("{{kp}} in the term-sheet prepared_by " in error for error in reported)
    assert not any("{{kd}}" in error for error in reported)
    assert "Test {{kd}} and " in "".join(
        node.text or "" for node in document.element.body.iter(f"{W}t")
    )


def test_plain_text_has_no_escape_for_a_term_reference(tmp_path: Path) -> None:
    source = COVER.replace('"{{target}}"', '"\\\\{{target}}"')
    document, errors = render(_write(tmp_path, source), strict=False)
    assert "Term reference {{target}} in the frontmatter subject_company " + NOT_APPLIED in errors
    cells = [cell.text for table in document.tables for row in table.rows for cell in row.cells]
    assert "\\{{target}}" in cells


def test_a_declared_term_in_the_term_sheet_confirmation_box_is_reported(tmp_path: Path) -> None:
    source = """---
profile: term-sheet
title: 가상 Term Sheet
prepared_by: 가상증권㈜
disclaimer: 가상 거래 검토용 예시이다.
terms:
  company: "가상개발㈜"
  spc: "가상제일차㈜"
confirmation:
  intro: "{{company}}은 아래를 확인합니다."
  items: ["{{spc}} 확인", "`{{spc}}`는 코드"]
  signature: "{{company}}"
---
## 1. 개요

{{company}}의 가상 거래이다.

CONFIRMATION
"""
    drawn = source.replace("CONFIRMATION", "```confirmation\n```")
    document, errors = render(_write(tmp_path, source.replace("CONFIRMATION", "")), strict=False)
    assert errors == []
    source = drawn
    with pytest.raises(StrictValidationError) as rejection:
        render(_write(tmp_path, source))
    message = str(rejection.value)
    assert "{{company}} in the term-sheet confirmation " + NOT_APPLIED in message
    assert "{{spc}} in the term-sheet confirmation " + NOT_APPLIED in message
    document, errors = render(_write(tmp_path, source), strict=False)
    assert _reported(errors) == [
        "Term reference {{company}} in the term-sheet confirmation " + NOT_APPLIED,
        "Term reference {{spc}} in the term-sheet confirmation " + NOT_APPLIED,
    ]
    shown = "".join(node.text or "" for node in document.element.body.iter(f"{W}t"))
    assert "{{company}}은 아래를 확인합니다." in shown
    assert "{{spc}}는 코드" in shown
