"""End-to-end contracts for the opt-in, source-backed IB drafting workflow."""

import json
from hashlib import sha256
from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document

from chart_renderer import parse_chart_spec
from content_checks import locked_text
from data_evidence import prepare
from data_spec import DataError
from docx_audit import inspect_terms
from scripts.data_report import generate, main

SAMPLES = Path(__file__).resolve().parents[1] / "samples/data"


def changed(tmp_path: Path, name: str, *edits: tuple[str, str]) -> Path:
    text = (SAMPLES / f"{name}.json").read_text("utf-8")
    for old, new in edits:
        assert old in text
        text = text.replace(old, new, 1)
    path = tmp_path / "brief.json"
    path.write_text(text, "utf-8")
    return path


@pytest.mark.parametrize(
    ("name", "expected", "bars"),
    [
        ("dcm", ["4,700억원", "66.0%"], [3100, 700, 900]),
        ("credit", ["3,600억원", "3.00배"], [4500, 900, 3600]),
        ("performance", ["12.5%", "8.0%"], [12000, 13500]),
    ],
)
def test_source_to_summary_table_and_chart(
    tmp_path: Path, name: str, expected: list[str], bars: list[int]
) -> None:
    source = SAMPLES / f"{name}.json"
    job = tmp_path / name
    outcome = generate(source, job)

    doc = Document(outcome["document"])
    assert outcome["summary_paragraphs"] == 2 and outcome["compared"] == 2
    assert outcome["delivery_readiness"]["blockers"] == {}
    comparison = json.loads((job / "render/result.json").read_text("utf-8"))["expected_terms"]
    assert (comparison["status"], comparison["checked"]) == ("matched", 2)
    assert not any("작성일:" in p.text for p in doc.paragraphs)
    assert any("기준일: 2026-09-30" in p.text for p in doc.paragraphs)
    assert all(text in (job / "summary.txt").read_text("utf-8") for text in expected)
    chart = (job / "draft.md").read_text("utf-8").split("```chart\n")[1].split("```")[0]
    assert parse_chart_spec(chart).series[0].values == bars
    assert len(doc.inline_shapes) == 1
    ledger = json.loads((job / "source-ledger.json").read_text("utf-8"))
    assert ledger["brief_sha256"] == sha256(source.read_bytes()).hexdigest()
    assert inspect_terms(doc).failed_checks == []
    for text in expected:
        assert any(
            "".join(row._tr.xpath(".//w:t/text()")).endswith(text) for row in doc.tables[0].rows
        )


def test_changed_money_is_rechecked_inside_word_and_summary(tmp_path: Path) -> None:
    job = tmp_path / "out"
    outcome = generate(SAMPLES / "dcm.json", job)
    doc = Document(outcome["document"])
    assert json.loads((job / "render/result.json").read_text("utf-8"))["table_totals_checked"] == 1
    for node in doc.element.body.xpath(".//w:sdt[w:sdtPr/w:tag/@w:val='ibrep:term:total']"):
        node.xpath(".//w:t", namespaces=doc.element.nsmap)[0].text = "4,900"
    assert "total = bonds" in inspect_terms(doc).failed_checks[0]
    missing, count = locked_text(doc, (job / "summary.txt").read_text("utf-8"))
    assert count == 2 and [item["line"] for item in missing] == [1]


@pytest.mark.parametrize(
    ("old", "new", "reason"),
    [
        ('"4700"', '"4900"', "total"),
        ('"66.0"', '"65.9"', "public_share"),
        ('"3100"', '"1e999"', "자릿수"),
        ('"3100"', '"NaN"', "십진수"),
        ('"3100"', "3100", "문자열"),
        ('"3100"', '"-1"', "음수"),
        ('"3100"', '"0.0000001"', "소수"),
        ('"3100"', '"3100","value":"3100"', "중복"),
        ('"억원"', '"USD"', "통화"),
        ('"2026-09-30"', '"2026-10-01"', "기준일"),
        ('"2026-09-30"', '"2026-02-30"', "as_of"),
        ('"maturity",', '"absent",', "출처"),
        ('"loans":', '"other":', "필수"),
        ('"template":', '"workbook":"outsider.xlsx","template":', "허용"),
        ('"가상전자"', '"![x](image.png)"', "공개"),
    ],
)
def test_bad_or_unsupported_inputs_never_save(
    tmp_path: Path, old: str, new: str, reason: str
) -> None:
    source = changed(tmp_path, "dcm", (old, new))
    job = tmp_path / "out"
    with pytest.raises(DataError, match=reason):
        generate(source, job, external=True)
    assert not job.exists()


def test_empty_comparisons_are_not_reported_as_verified(tmp_path: Path) -> None:
    raw = json.loads((SAMPLES / "credit.json").read_text("utf-8"))
    del raw["compare"]
    path = tmp_path / "no-comparison.json"
    path.write_text(json.dumps(raw), "utf-8")
    job = tmp_path / "no-baseline"
    generate(path, job)
    ledger = json.loads((job / "source-ledger.json").read_text("utf-8"))
    assert ledger["comparison"] == "not_requested"
    result = json.loads((job / "render/result.json").read_text("utf-8"))
    assert result["expected_terms"]["status"] == "not_requested"
    assert not (job / "known-terms.json").exists()
    assert len(ledger["formulas"]) == 2


def test_negative_margin_half_step_uses_display_precision(tmp_path: Path) -> None:
    source = changed(tmp_path, "performance", ('"1080"', '"-6.75"'), ('"0.08"', '"-0.001"'))
    assert prepare(source).calculation.figures["margin"].label == "-0.1%"


def test_zero_denominator_is_not_a_zero_multiple(tmp_path: Path) -> None:
    with pytest.raises(DataError, match="분모"):
        prepare(changed(tmp_path, "credit", ('"1200"', '"0"')))


def test_external_copy_and_existing_job_are_protected(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    job = tmp_path / "report"
    source = changed(tmp_path, "dcm", ("2쪽 공모 회사채", "internal-account"))
    args = [str(source), "--output-dir", str(job), "--external"]
    assert main(args) == 0
    printed = capsys.readouterr().out
    assert "internal-account" not in printed and "4,700" not in printed
    path = Path(json.loads(printed)["document"])
    with ZipFile(path) as package:
        parts = b"\n".join(package.read(key) for key in package.namelist())
    assert b"4,700" in parts and b"internal-account" not in parts
    assert all(token not in parts for token in (b"ibrep:term:", b"ibrep.term.", b"ibrep.checks"))
    before = path.read_bytes()
    assert main(args) == 1
    assert path.read_bytes() == before


def test_an_input_is_not_its_own_comparison(tmp_path: Path) -> None:
    """2026-12-20 review: nothing noticed this refusal being removed."""
    raw = json.loads((SAMPLES / "dcm.json").read_text("utf-8"))
    raw["compare"]["bonds"] = dict(raw["inputs"]["bonds"])
    path = tmp_path / "self-check.json"
    path.write_text(json.dumps(raw), "utf-8")
    with pytest.raises(DataError, match="재사용"):
        prepare(path)
