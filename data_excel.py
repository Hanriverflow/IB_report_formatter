"""Read only explicitly bound numeric cells from a bounded XLSX snapshot."""

import re
import zlib
from collections.abc import Mapping
from dataclasses import dataclass
from decimal import Decimal
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from typing import Final
from zipfile import ZIP_DEFLATED, ZIP_STORED, BadZipFile, ZipFile

from lxml import etree

from data_spec import Brief, Cell, DataError, decimal_value
from docx_audit import _parse_xml_part
from input_safety import read_input_file

_S: Final = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_REL: Final = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG: Final = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_TARGET: Final = re.compile(r"(?:/xl/)?worksheets/[A-Za-z0-9_-]+\.xml")
_ADDRESS: Final = re.compile(r"\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})")


@dataclass(frozen=True, slots=True)
class Workbook:
    values: Mapping[Cell, Decimal]
    cached: frozenset[Cell]
    digest: str | None


def _part(archive: ZipFile, path: str, tag: str) -> etree._Element:
    try:
        info = archive.getinfo(path)
    except KeyError as exc:
        raise DataError("Excel 구성 파일이 누락되었습니다.") from exc
    if (
        info.file_size > 16 * 1024**2
        or info.compress_type not in (ZIP_STORED, ZIP_DEFLATED)
        or info.flag_bits & 1
    ):
        raise DataError("Excel 구성 파일의 크기 또는 압축 방식이 지원 범위를 벗어났습니다.")
    root = _parse_xml_part(archive.read(info))
    if root is None or root.tag != tag:
        raise DataError("Excel XML 구조가 잘못되었거나 DTD가 있습니다.")
    return root


def _sheets(archive: ZipFile, wanted: set[str]) -> dict[str, str]:
    book = _part(archive, "xl/workbook.xml", _S + "workbook")
    rels = _part(archive, "xl/_rels/workbook.xml.rels", _PKG + "Relationships")
    links = {link.get("Id"): link for link in rels.findall(_PKG + "Relationship")}
    if len(links) != len(rels.findall(_PKG + "Relationship")) or None in links:
        raise DataError("Excel 관계 식별자가 중복되었거나 누락되었습니다.")
    paths: dict[str, str] = {}
    for sheet in book.iterfind(f"{_S}sheets/{_S}sheet"):
        name = sheet.get("name", "")
        if name not in wanted:
            continue
        link = links.get(sheet.get(f"{{{_REL}}}id"))
        if (
            link is None
            or link.get("TargetMode", "Internal") != "Internal"
            or link.get("Type") != _REL + "/worksheet"
            or not _TARGET.fullmatch(link.get("Target", ""))
        ):
            raise DataError("통합문서 내부의 일반 워크시트만 사용할 수 있습니다.")
        path = "xl/" + link.get("Target").removeprefix("/xl/")
        if name in paths or path in paths.values():
            raise DataError("Excel 시트가 중복 지정되었습니다.")
        paths[name] = path
    if wanted != paths.keys():
        raise DataError("지정한 Excel 시트가 없습니다.")
    return paths


def _position(address: str) -> tuple[int, int] | None:
    match = _ADDRESS.fullmatch(address)
    if match is None:
        return None
    column = 0
    for letter in match[1]:
        column = column * 26 + ord(letter) - 64
    return column, int(match[2])


def _formula_ranges(sheet: etree._Element) -> list[tuple[int, int, int, int]]:
    """Ranges a formula fills beyond its own cell: array formulas, spills, data tables.

    Only the first cell of such a range carries `<f>` (with `ref`); the other
    result cells hold a bare `<v>` and are formula results all the same.
    """
    ranges = []
    for formula in sheet.iter(_S + "f"):
        ref = formula.get("ref")
        # A shared formula's ref may span cells that do not use it; those that do carry <f>.
        if ref is None or formula.get("t") not in ("array", "dataTable"):
            continue
        first, _, last = ref.partition(":")
        start, end = _position(first), _position(last or first)
        if start is None or end is None:
            raise DataError("Excel 수식 범위를 읽을 수 없습니다.")
        ranges.append(
            (
                min(start[0], end[0]),
                min(start[1], end[1]),
                max(start[0], end[0]),
                max(start[1], end[1]),
            )
        )
    return ranges


def _within(address: str, ranges: list[tuple[int, int, int, int]]) -> bool:
    position = _position(address)
    if position is None or not ranges:
        return False
    column, row = position
    return any(a <= column <= c and b <= row <= d for a, b, c, d in ranges)


def _read_cells(archive: ZipFile, brief: Brief, cells: set[Cell]) -> Workbook:
    entries = archive.infolist()
    if (
        len(entries) > 4096
        or len({entry.filename.casefold() for entry in entries}) != len(entries)
        or sum(entry.file_size for entry in entries) > 64 * 1024**2
    ):
        raise DataError("Excel 압축 파일에 중복 항목이 있거나 허용 크기를 초과했습니다.")
    inputs = {item.origin for item in brief.inputs.values() if isinstance(item.origin, Cell)}
    values: dict[Cell, Decimal] = {}
    cached: set[Cell] = set()
    sheets = _sheets(archive, {cell.sheet for cell in cells})
    for name, path in sheets.items():
        sheet = _part(archive, path, _S + "worksheet")
        results = _formula_ranges(sheet)
        for node in sheet.iterfind(f"{_S}sheetData/{_S}row/{_S}c"):
            cell = Cell(name, node.get("r", ""))
            if cell not in cells:
                continue
            if cell in values:
                raise DataError(f"{cell.address}: 중복된 셀입니다.")
            if node.find(_S + "f") is not None or _within(cell.address, results):
                if cell in inputs:
                    raise DataError(f"{cell.address}: 수식 셀은 대조값으로만 사용할 수 있습니다.")
                cached.add(cell)
            numbers = node.findall(_S + "v")
            # A comment or other node inside <v> would leave only the text before it.
            if (
                node.get("t", "n") != "n"
                or len(numbers) != 1
                or len(numbers[0])
                or not numbers[0].text
            ):
                raise DataError(
                    f"{cell.address}: 저장된 숫자가 없습니다. 오류·빈칸·문자는 불가합니다."
                )
            values[cell] = decimal_value(numbers[0].text, cell.address)
    for cell in cells:
        if cell not in values:
            raise DataError(f"{cell.address}: 지정한 Excel 셀이 없습니다.")
    return Workbook(values, frozenset(cached), None)


def read_workbook(brief: Brief, path: Path | None) -> Workbook:
    """Read only the operator's XLSX. Never follow hyperlinks or calculate formulas."""
    cells = [
        item.origin
        for item in (*brief.inputs.values(), *brief.compare.values())
        if isinstance(item.origin, Cell)
    ]
    if not cells and path is None:
        return Workbook({}, frozenset(), None)
    if not cells or path is None or path.suffix.lower() != ".xlsx":
        raise DataError("셀 지정과 --workbook 파일(.xlsx)을 함께 입력하세요.")
    if len(cells) != len(set(cells)):
        raise DataError("같은 Excel 셀을 두 항목에 재사용할 수 없습니다.")
    data = read_input_file(path)
    try:
        with ZipFile(BytesIO(data)) as archive:
            result = _read_cells(archive, brief, set(cells))
    except (BadZipFile, zlib.error, EOFError, NotImplementedError, UnicodeError) as exc:
        raise DataError("Excel 파일을 읽을 수 없습니다.") from exc
    return Workbook(result.values, result.cached, sha256(data).hexdigest())
