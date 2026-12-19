"""Trace source changes through the checks and term references of data-backed memos."""

from dataclasses import dataclass
from typing import TypedDict

from data_spec import KRW_UNITS, Json
from document_model import Chart, DocumentModel, Paragraph, Table
from numeric_checks import check_names, parse_checks
from term_variables import TERM_KEY_RE


class EvidenceError(ValueError):
    """The supplied evidence is inconsistent or incomplete."""


def mapping(value: Json) -> dict[str, Json]:
    if not isinstance(value, dict):
        raise EvidenceError("검토 자료의 JSON 객체가 누락되었거나 잘못되었습니다.")
    return value


def strings(value: Json) -> list[str]:
    if not isinstance(value, list) or len(value) > 200:
        raise EvidenceError("200개 이하의 문자열 목록이 필요합니다.")
    items: list[str] = []
    for item in value:
        if not isinstance(item, str) or not item.strip() or len(item) > 2000:
            raise EvidenceError("비어 있지 않은 짧은 문자열이 필요합니다.")
        items.append(item)
    return items


@dataclass(frozen=True, slots=True)
class Ledger:
    record: dict[str, Json]
    inputs: dict[str, Json]
    compared: dict[str, Json]
    display: dict[str, Json]
    dependencies: dict[str, set[str]]
    uses: dict[str, list[str]]
    binding: str


def _uses(model: DocumentModel, bars: list[str]) -> dict[str, list[str]]:
    """Read paragraph and table locations from parsed runs, including for external copies."""
    places: dict[str, list[str]] = {}
    paragraph = table = 0
    for element in model.elements:
        content = element.content
        if isinstance(content, Paragraph):
            paragraph += 1
            for run in content.runs:
                if run.term_key:
                    places.setdefault(run.term_key, []).append(f"paragraph:{paragraph}")
        if isinstance(content, Table):
            table += 1
            for i, row in enumerate(content.rows, 1):
                for j, cell in enumerate(row.cells, 1):
                    for run in cell.runs:
                        if run.term_key:
                            places.setdefault(run.term_key, []).append(f"table:{table}:{i}:{j}")
    for index, key in enumerate(bars, 1):
        places.setdefault(key, []).append(f"chart:1:{index}")
    return places


def ledger(record: dict[str, Json], model: DocumentModel, digest: str) -> Ledger:
    """A legacy ledger without its own draft hash is explicitly marked unbound."""
    if record.get("scope") != "internal_only" or record.get("draft_sha256", digest) != digest:
        raise EvidenceError("근거 기록이 이 원고와 일치하지 않습니다.")
    data = mapping(record.get("evidence"))
    inputs = mapping(data.get("inputs"))
    compared = mapping(data.get("compared"))
    display = mapping(data.get("display"))
    formulas = strings(record.get("formulas"))
    bars = strings(record.get("chart_keys"))
    terms = model.metadata.extra.get("terms", {})
    if not inputs or len(display) > 32 or set(display) != set(terms):
        raise EvidenceError("근거 기록의 지표와 원고 변수가 다릅니다.")
    for key, value in display.items():
        allowed = {terms[key] + unit for unit in (*KRW_UNITS, "%", "배")}
        if not TERM_KEY_RE.fullmatch(key) or value not in [*allowed, "USD " + terms[key]]:
            raise EvidenceError("근거 기록과 표시값이 다릅니다.")
    if formulas != model.metadata.extra.get("checks") or not set(bars) <= display.keys():
        raise EvidenceError("근거 기록의 산식 또는 차트 키가 잘못되었습니다.")
    charts = [e.content.spec for e in model.elements if isinstance(e.content, Chart)]
    if (
        len(charts) != 1
        or charts[0] is None
        or len(charts[0].series) != 1
        or len(set(bars)) != len(bars)
        or [float(terms[key].replace(",", "")) for key in bars] != charts[0].series[0].values
    ):
        raise EvidenceError("차트 키와 실제 원고의 수치가 다릅니다.")
    deps: dict[str, set[str]] = {}
    for check in parse_checks(formulas):
        names = check_names([check])
        if check.left[0] != "name" or not set(names) <= display.keys():
            raise EvidenceError("근거 기록의 산식이 잘못되었습니다.")
        deps[names[0]] = set(names[1:])
    if set(inputs) | set(deps) != set(display) or not compared.keys() <= display.keys():
        raise EvidenceError("근거 기록에서 입력 또는 계산 항목이 누락되었습니다.")
    binding = "matched" if "draft_sha256" in record else "legacy_unbound"
    return Ledger(record, inputs, compared, display, deps, _uses(model, bars), binding)


class Impact(TypedDict):
    changed_inputs: list[str]
    changed_comparisons: list[str]
    changed_evidence: list[str]
    affected: list[str]
    changed_display: list[str]
    previous_locations: dict[str, list[str]]
    locations: dict[str, list[str]]
    bindings: list[str]


def impact(before: Ledger, after: Ledger) -> Impact:
    """Keep changes in supporting evidence distinct from changes in displayed figures."""
    fields = (
        "as_of",
        "basis",
        "template",
        "workbook_sha256",
        "brief_sha256",
        "presentation_sha256",
        "institution_sha256",
        "formulas",
        "chart_keys",
    )
    metadata = [key for key in fields if before.record.get(key) != after.record.get(key)]
    old, new = mapping(before.record["evidence"]), mapping(after.record["evidence"])
    metadata.extend(k for k in ("subject", "sources") if old.get(k) != new.get(k))
    keys = before.display.keys() | after.display.keys()
    inputs = sorted(k for k in keys if before.inputs.get(k) != after.inputs.get(k))
    compared = sorted(k for k in keys if before.compared.get(k) != after.compared.get(k))
    displayed = sorted(k for k in keys if before.display.get(k) != after.display.get(k))
    affected = set(inputs) | set(displayed) | set(compared)
    if set(metadata) - {"brief_sha256", "workbook_sha256"}:
        affected.update(keys)
    for _ in range(len(keys)):
        previous = len(affected)
        for item in (before, after):
            affected.update(k for k, deps in item.dependencies.items() if deps & affected)
        if len(affected) == previous:
            break
    return {
        "changed_inputs": inputs,
        "changed_comparisons": compared,
        "changed_evidence": metadata,
        "changed_display": displayed,
        "affected": sorted(affected),
        "previous_locations": {k: before.uses.get(k, []) for k in sorted(affected)},
        "locations": {k: after.uses.get(k, []) for k in sorted(affected)},
        "bindings": [before.binding, after.binding],
    }
