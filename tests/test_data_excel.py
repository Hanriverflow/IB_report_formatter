"""Explicit XLSX selection, unit handling, and saved formula cross-checks."""

import json
from hashlib import sha256
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

import pytest

from data_evidence import prepare
from data_spec import DataError
from scripts.data_report import generate

EXCEL = Path(__file__).resolve().parents[1] / "samples/data/dcm-excel.json"
S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P = "http://schemas.openxmlformats.org/package/2006/relationships"
ROWS = """
<row r="2"><c r="B2"><v>3100</v></c></row>
<row r="3"><c r="B3"><v>700</v></c></row>
<row r="4"><c r="B4" t="n"><v>900</v></c></row>
<row r="5"><c r="B5"><f>SUM(B2:B4)</f><v>4700</v></c></row>
<row r="6"><c r="B6"><f>B2/B5</f><v>0.6595744680851063</v></c></row>
"""


def workbook(tmp_path: Path, old: str = "", new: str = "") -> Path:
    parts = {
        "xl/workbook.xml": (
            f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>'
            '<sheet name="만기" sheetId="2" r:id="rId7"/></sheets></workbook>'
        ),
        "xl/_rels/workbook.xml.rels": (
            f'<Relationships xmlns="{P}"><Relationship Id="rId7" Type="{R}/worksheet" '
            'Target="/xl/worksheets/sheet9.xml"/></Relationships>'
        ),
        "xl/worksheets/sheet9.xml": (
            f'<worksheet xmlns="{S}"><sheetData>{ROWS}</sheetData></worksheet>'
        ),
    }
    path = tmp_path / "model.xlsx"
    assert any(old in xml for xml in parts.values())
    with ZipFile(path, "x", ZIP_DEFLATED) as archive:
        for name, xml in parts.items():
            archive.writestr(name, xml.replace(old, new))
    return path


def test_sheet_relationship_and_cached_comparisons(tmp_path: Path) -> None:
    path = workbook(tmp_path, "/xl/worksheets/", "worksheets/")
    report = prepare(EXCEL, path)
    ledger = json.loads(report.ledger())
    assert ledger["workbook_sha256"] == sha256(path.read_bytes()).hexdigest()
    assert ledger["evidence"]["inputs"]["bonds"]["raw"] == "3100"
    assert ledger["evidence"]["compared"]["public_share"]["kind"] == "cached_formula"
    assert ledger["evidence"]["display"]["public_share"] == "66.0%"
    assert "model.xlsx" not in report.document.markdown and "B2" not in report.document.markdown


@pytest.mark.parametrize(
    ("old", "new", "reason"),
    [
        ("<v>4700", "<v>4900", "total"),
        ("<v>3100", "<v>3400", "total"),
        ("<v>3100", "<f>3000+100</f><v>3100", "수식 셀"),
        ("<v>4700</v>", "", "저장된 숫자"),
        ('r="B2"', 'r="B2" t="e"', "저장된 숫자"),
        ('r="B2"', 'r="B3"', "중복"),
        ('r="B2"', 'r="D2"', "B2"),
        ("만기", "미지정", "시트"),
        # 2026-12-20 review: only the master cell of an array formula or data table
        # carries <f>; its other result cells were read as typed numbers.
        (
            '<row r="2">',
            '<row r="1"><c r="B1"><f t="array" ref="B1:B4">A1:A4*2</f><v>1</v></c></row>'
            '<row r="2">',
            "수식 셀",
        ),
        (
            '<row r="2">',
            '<row r="1"><c r="A1"><f t="dataTable" ref="A1:C3" r1="A9"/><v>1</v></c></row>'
            '<row r="2">',
            "수식 셀",
        ),
        ("<v>3100", "<v>31<!--x-->00", "저장된 숫자"),
        ("<worksheet ", "<!DOCTYPE worksheet><worksheet ", "DTD"),
        ("<v>700", "<v>1e500", "자릿수"),
        ('Target="', 'TargetMode="External" Target="', "내부"),
        ("/xl/worksheets/", "../worksheets/", "내부"),
    ],
)
def test_invalid_excel_is_not_silently_used(
    tmp_path: Path, old: str, new: str, reason: str
) -> None:
    invalid = workbook(tmp_path, old, new)
    with pytest.raises(DataError, match=reason):
        generate(EXCEL, tmp_path / "new", workbook=invalid)
    assert not (tmp_path / "new").exists()


def test_missing_workbook_never_falls_back_to_adjacent_file(tmp_path: Path) -> None:
    workbook(tmp_path)
    path = tmp_path / "report.json"
    path.write_bytes(EXCEL.read_bytes())
    with pytest.raises(DataError, match="workbook"):
        prepare(path)


def test_only_supplied_comparison_cells_reach_word_baseline(tmp_path: Path) -> None:
    job = tmp_path / "job"
    result = generate(EXCEL, job, workbook=workbook(tmp_path), external=True)
    assert result["cached_formulas"] == 2
    assert json.loads((job / "known-terms.json").read_text("utf-8")) == {
        "total": "4,700",
        "public_share": "66.0",
    }
    review = (job / "review.txt").read_text("utf-8")
    assert "Excel 저장 수식값 2개" in review and "기준값 2개 대조" in review
    assert "4,700" not in review and "66.0" not in review


def test_an_encrypted_entry_is_refused_before_it_is_read(tmp_path: Path) -> None:
    """2026-12-20 review: nothing noticed this refusal being removed; reading raised RuntimeError."""
    path = workbook(tmp_path)
    data = bytearray(path.read_bytes())
    for signature, offset in ((b"PK\x03\x04", 6), (b"PK\x01\x02", 8)):
        at = data.find(signature)
        while at != -1:
            data[at + offset] |= 1  # general purpose bit 0: encrypted
            at = data.find(signature, at + 4)
    path.write_bytes(bytes(data))
    with pytest.raises(DataError, match="압축 방식"):
        generate(EXCEL, tmp_path / "new", workbook=path)
    assert not (tmp_path / "new").exists()


def test_a_comparison_cell_inside_an_array_formula_counts_as_a_saved_formula(
    tmp_path: Path,
) -> None:
    plain = workbook(tmp_path, "<f>SUM(B2:B4)</f>", "")
    assert generate(EXCEL, tmp_path / "plain", workbook=plain)["cached_formulas"] == 1
    plain.unlink()
    spilled = workbook(
        tmp_path,
        '<row r="5"><c r="B5"><f>SUM(B2:B4)</f>',
        '<row r="5"><c r="A5"><f t="array" ref="A5:B5">X1:Y1</f><v>0</v></c><c r="B5">',
    )
    assert generate(EXCEL, tmp_path / "spilled", workbook=spilled)["cached_formulas"] == 2


@pytest.mark.parametrize(
    "master",
    [
        '<row r="1"><c r="B1"><f t="shared" ref="B1:B4" si="0">A1*2</f><v>1</v></c></row>',
        '<row r="1"><c r="A1"><f t="shared" ref="A1:C4" si="0">D1*2</f><v>1</v></c>'
        '<c r="C1"><f t="shared" si="0"/><v>1</v></c></row>',
    ],
)
def test_a_typed_number_inside_a_shared_formula_range_is_still_an_input(
    tmp_path: Path, master: str
) -> None:
    """Final review of 2026-12-20: a cell uses a shared formula only with its own <f>."""
    book = workbook(tmp_path, '<row r="2">', master + '<row r="2">')
    result = generate(EXCEL, tmp_path / "out", workbook=book)
    assert result["ok"] and result["cached_formulas"] == 2


def test_an_unreadable_formula_range_is_refused(tmp_path: Path) -> None:
    book = workbook(
        tmp_path,
        '<row r="2">',
        '<row r="1"><c r="A1"><f t="array" ref="가:나">X1</f><v>1</v></c></row><row r="2">',
    )
    with pytest.raises(DataError, match="수식 범위"):
        generate(EXCEL, tmp_path / "out", workbook=book)
