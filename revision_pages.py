"""Prioritise pages for a human. Machine observations never constitute visual review."""

from hashlib import sha256
from pathlib import Path
from typing import TypedDict

from data_spec import Json
from input_safety import read_input_file
from revision_inputs import child, json_value
from revision_sources import EvidenceError, mapping


class PageIssue(TypedDict):
    page: int
    kind: str


class PageReview(TypedDict):
    status: str
    manifest_sha256: str | None
    pages: int | None
    expected: int | None
    findings: list[PageIssue]


def _signals(value: Json) -> dict[str, Json]:
    signals = mapping(value)
    for key in ("bodyCharacters", "inlineShapes", "tables"):
        number = signals.get(key)
        if type(number) is not int or number < 0:
            raise EvidenceError("Word 페이지의 집계값이 잘못되었습니다.")
    for key in ("endsHeading", "endsTable", "continuesTable", "startsSource"):
        if type(signals.get(key)) is not bool:
            raise EvidenceError("Word 페이지의 경계 정보가 잘못되었습니다.")
    return signals


def _findings(signals: list[dict[str, Json]]) -> list[PageIssue]:
    found: list[PageIssue] = []
    for index, page in enumerate(signals, 1):
        count = page["bodyCharacters"]
        if not page["tables"] and not page["inlineShapes"] and isinstance(count, int):
            if not count:
                found.append({"page": index, "kind": "blank_body"})
            elif count < 40 and index < len(signals):
                found.append({"page": index, "kind": "sparse_body"})
        if page["endsHeading"]:
            found.append({"page": index, "kind": "trailing_heading"})
        if page["continuesTable"]:
            found.append({"page": index, "kind": "table_continuation"})
        if index > 1 and page["startsSource"] and signals[index - 2]["endsTable"]:
            found.append({"page": index, "kind": "separated_source"})
    return found


def page_review(path: Path | None, digest: str, prior: int | None = None) -> PageReview:
    """Require exactly one source match and verify every PNG from the manifest folder."""
    report: PageReview = {
        "status": "not_requested",
        "manifest_sha256": None,
        "pages": None,
        "expected": None,
        "findings": [],
    }
    if path is None:
        return report
    raw = read_input_file(path)
    records = json_value(raw)
    if not isinstance(records, list):
        raise EvidenceError("Word 페이지 목록을 읽을 수 없습니다.")
    matches = [
        record
        for record in records
        if isinstance(record, dict) and str(record.get("sourceSha256")).lower() == digest
    ]
    if len(matches) != 1:
        raise EvidenceError("문서와 일치하는 Word QA 기록이 정확히 하나 필요합니다.")
    item = matches[0]
    pages, count, expected = item.get("pages"), item.get("pageCount"), item.get("expectedPages")
    if (
        item.get("sourceUnchanged") is not True
        or str(item.get("sourceSha256After")).lower() != digest
        or type(count) is not int
        or type(expected) is not int
        or expected < 0
        or not isinstance(pages, list)
        or not 1 <= count == len(pages) <= 1000
    ):
        raise EvidenceError("Word 페이지 수 또는 문서 해시가 잘못되었습니다.")
    signals = []
    for index, page in enumerate(pages, 1):
        entry = mapping(page)
        name = Path(str(entry.get("path")).replace("\\", "/")).name
        if not name.endswith(f"-page-{index:03d}.png") or entry.get("page") != index:
            raise EvidenceError("Word 페이지 번호와 파일명이 일치하지 않습니다.")
        image = read_input_file(child(path.parent, name))
        if (
            not image.startswith(b"\x89PNG\r\n\x1a\n")
            or sha256(image).hexdigest() != str(entry.get("sha256")).lower()
        ):
            raise EvidenceError(f"{index}쪽 이미지가 QA 기록과 다릅니다.")
        if "signals" in entry:
            signals.append(_signals(entry["signals"]))
    report["manifest_sha256"] = sha256(raw).hexdigest()
    report["pages"], report["expected"] = count, expected
    report["status"] = "count_only"
    if len(signals) == count:
        report["status"] = "checked"
        report["findings"] = _findings(signals)
    if expected and expected != count:
        report["findings"].append({"page": count, "kind": "unexpected_count"})
    if prior and count - prior >= max(2, (prior + 3) // 4):
        report["findings"].append({"page": count, "kind": "page_growth"})
    return report
