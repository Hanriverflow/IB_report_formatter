"""Explicit, path-free source declarations for the optional IB drafting step."""

import json
import re
from collections.abc import Mapping
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from hashlib import sha256
from pathlib import Path
from typing import Final

from input_safety import read_input_file, validate_xml_strings
from term_variables import TERM_KEY_RE

type Json = str | int | float | bool | None | list[Json] | dict[str, Json]


class DataError(ValueError):
    """A source or check cannot support the requested report."""


@dataclass(frozen=True, slots=True)
class Cell:
    sheet: str
    address: str


@dataclass(frozen=True, slots=True)
class Quotation:
    location: str
    value: Decimal


@dataclass(frozen=True, slots=True)
class Evidence:
    source: str
    unit: str
    origin: Cell | Quotation


@dataclass(frozen=True, slots=True)
class Brief:
    template: str
    subject: str
    as_of: date
    unit: str
    sources: Mapping[str, str]
    inputs: Mapping[str, Evidence]
    compare: Mapping[str, Evidence]
    digest: str


KRW_UNITS: Final = ("원", "천원", "만원", "백만원", "억원", "조원")
_DECIMAL: Final = re.compile(r"[+-]?[0-9]+(?:\.[0-9]+)?(?:[eE][+-]?[0-9]{1,3})?")
_CELL: Final = re.compile(r"([A-Z]{1,3})([1-9][0-9]{0,6})")
_PUBLIC: Final = re.compile(r"[\w가-힣 ()·.,&㈜/+-]+")


def decimal_value(text: str, key: str) -> Decimal:
    """Read bounded base-10 data, never a formatted cell or a float."""
    if len(text) > 64 or not _DECIMAL.fullmatch(text):
        raise DataError(f"{key}: 유한한 십진수가 필요합니다.")
    number = Decimal(text)
    exponent = number.as_tuple().exponent
    if not isinstance(exponent, int) or abs(exponent) > 30 or abs(number.adjusted()) > 30:
        raise DataError(f"{key}: 숫자의 자릿수 범위를 벗어났습니다.")
    return number.copy_abs() if not number else number


def _unique(pairs: list[tuple[str, Json]]) -> dict[str, Json]:
    items: dict[str, Json] = {}
    for key, item in pairs:
        if key in items:
            raise DataError("JSON 키가 중복되었습니다.")
        items[key] = item
    return items


def _mapping(value: Json, field: str) -> dict[str, Json]:
    if not isinstance(value, dict) or len(value) > 32:
        raise DataError(f"{field}: 항목 32개 이하의 객체가 필요합니다.")
    return value


def _text(value: Json, field: str) -> str:
    if (
        not isinstance(value, str)
        or not 1 <= len(value) <= 100
        or value.strip() != value
        or not value.isprintable()
    ):
        raise DataError(f"{field}: 비어 있지 않은 한 줄 문자열이 필요합니다.")
    return value


def _public(value: Json, field: str) -> str:
    label = _text(value, field)
    if not _PUBLIC.fullmatch(label) or not any(c.isalnum() for c in label):
        raise DataError(f"{field}: 공개 표기에 사용할 짧은 이름을 입력하세요.")
    return label


def _date(value: Json) -> date:
    text = _text(value, "as_of")
    try:
        day = date.fromisoformat(text)
    except ValueError as exc:
        raise DataError("as_of: 유효한 YYYY-MM-DD가 필요합니다.") from exc
    if day.isoformat() != text:
        raise DataError("as_of: YYYY-MM-DD로 입력하세요.")
    return day


def _evidence(value: Json, key: str, sources: Mapping[str, str]) -> Evidence:
    item = _mapping(value, key)
    source = _text(item.get("source"), key)
    if source not in sources:
        raise DataError(f"{key}: 등록되지 않은 출처입니다.")
    unit = _text(item.get("unit"), key)
    origin: Cell | Quotation
    if set(item) == {"source", "unit", "value", "location"}:
        origin = Quotation(
            _text(item["location"], key), decimal_value(_text(item["value"], key), key)
        )
    elif set(item) == {"source", "unit", "sheet", "cell"}:
        sheet = _text(item["sheet"], key)
        address = _text(item["cell"], key)
        match = _CELL.fullmatch(address)
        if (
            not match
            or int(match[2]) > 1048576
            or (len(match[1]) == 3 and match[1] > "XFD")
            or len(sheet) > 31
        ):
            raise DataError(f"{key}: Excel 시트명 또는 A1 셀 주소가 잘못되었습니다.")
        origin = Cell(sheet, address)
    else:
        raise DataError(f"{key}: location/value 또는 sheet/cell 한 쌍만 지정하세요.")
    return Evidence(source, unit, origin)


def read_brief(path: Path) -> Brief:
    """Bind the hash and all declarations to the same bounded byte snapshot."""
    data = read_input_file(path)
    if len(data) > 256 * 1024:
        raise DataError("원자료 명세는 256 KiB까지 허용합니다.")
    try:
        raw = _mapping(json.loads(data.decode("utf-8-sig"), object_pairs_hook=_unique), "brief")
    except (RecursionError, UnicodeError, json.JSONDecodeError) as exc:
        raise DataError("UTF-8 JSON 명세를 읽을 수 없습니다.") from exc
    validate_xml_strings(raw)
    required = {"template", "subject", "as_of", "unit", "sources", "inputs"}
    if set(raw) - {"compare"} != required:
        raise DataError("명세에 누락되거나 허용되지 않은 항목이 있습니다.")
    day = _date(raw["as_of"])
    unit = _text(raw["unit"], "unit")
    if unit not in (*KRW_UNITS, "USD"):
        raise DataError("지원하지 않는 금액 단위입니다.")
    sources: dict[str, str] = {}
    for key, spec in _mapping(raw["sources"], "sources").items():
        entry = _mapping(spec, "sources")
        if not TERM_KEY_RE.fullmatch(key) or set(entry) != {"name", "as_of"}:
            raise DataError("출처에는 식별자와 name, as_of가 필요합니다.")
        if _date(entry["as_of"]) != day:
            raise DataError(f"{key}: 보고서와 출처의 기준일이 다릅니다.")
        sources[key] = _public(entry["name"], "name")
    if len(set(sources.values())) != len(sources):
        raise DataError("서로 다른 출처에 같은 공개 이름을 쓸 수 없습니다.")

    def declarations(field: str) -> dict[str, Evidence]:
        result: dict[str, Evidence] = {}
        for key, spec in _mapping(raw.get(field, {}), field).items():
            if not TERM_KEY_RE.fullmatch(key):
                raise DataError(f"{field}: 잘못된 항목 식별자입니다.")
            result[key] = _evidence(spec, key, sources)
        return result

    inputs, compare = declarations("inputs"), declarations("compare")
    if {item.source for item in (*inputs.values(), *compare.values())} != set(sources):
        raise DataError("사용하지 않은 출처가 있습니다.")
    return Brief(
        _text(raw["template"], "template"),
        _public(raw["subject"], "subject"),
        day,
        unit,
        sources,
        inputs,
        compare,
        sha256(data).hexdigest(),
    )
