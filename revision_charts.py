"""Compare rendered chart pictures independently of hash-bound Markdown chart data."""

from collections.abc import Iterator
from dataclasses import asdict, dataclass
from hashlib import sha256
from typing import TypedDict

from docx.document import Document as DocxDocument
from docx.oxml.ns import qn

from content_checks import mask_identifiers
from document_model import Chart, ChartSpec, DocumentModel, NumberedChart


class ChartChange(TypedDict, total=False):
    kind: str
    chart: int
    previous_chart: int
    ref: str
    series: str
    category: str
    column: int
    before: float | str
    after: float | str
    fields: list[str]


@dataclass(frozen=True, slots=True)
class Plot:
    index: int
    ref: str
    spec: ChartSpec
    picture: str


def pictures(document: DocxDocument) -> list[str]:
    """Hash only picture parts marked by the renderer as charts."""
    result: list[str] = []
    cache: dict[str, str] = {}
    for mark in document.element.body.iter(qn("w:bookmarkStart")):
        if not mark.get(qn("w:name"), "").startswith("_ibrep_CHART_"):
            continue
        paragraph = next(mark.iterancestors(qn("w:p")), None)
        links = [] if paragraph is None else list(paragraph.iter(qn("a:blip")))
        if len(links) != 1:
            raise ChartEvidenceError("차트 그림을 식별할 수 없습니다.")
        key = links[0].get(qn("r:embed"))
        if key not in cache:
            if not key or key not in document.part.related_parts:
                raise ChartEvidenceError("차트 그림이 누락되었습니다.")
            cache[key] = sha256(document.part.related_parts[key].blob).hexdigest()
        result.append(cache[key])
    return result


class ChartEvidenceError(ValueError):
    """Chart source and rendered pictures must correspond one to one."""


def plots(model: DocumentModel, images: list[str]) -> dict[str, Plot]:
    charts = [
        e.content
        for e in model.elements
        if isinstance(e.content, Chart) and model.metadata.extra.get("charts") is True
    ]
    if len(charts) != len(images):
        raise ChartEvidenceError("차트 원고 수와 Word 그림 수가 다릅니다.")
    output: dict[str, Plot] = {}
    for index, (chart, image) in enumerate(zip(charts, images, strict=True), 1):
        key = chart.ref_id if isinstance(chart, NumberedChart) else f"#{index}"
        if chart.spec is None or key in output:
            raise ChartEvidenceError("차트 사양 또는 ID를 확인하세요.")
        output[key] = Plot(index, key, chart.spec, image)
    return output


def _data(spec: ChartSpec) -> Iterator[tuple[str, list[float]]]:
    for series in spec.series:
        yield series.name, series.values
    if spec.chart_type == "range":
        yield "low", spec.low
        yield "high", spec.high


def _reported(number: float) -> float | str:
    """The general result masker visits strings, but JSON numbers bypass it."""
    written = str(abs(number))
    masked = mask_identifiers(written)
    return number if masked == written else ("-" if number < 0 else "") + str(masked)


def _changes(old: Plot, new: Plot) -> Iterator[ChartChange]:
    """Use declared IDs where present; within a chart compare data by position."""
    common = ChartChange(chart=new.index, previous_chart=old.index, ref=new.ref)
    if old.index != new.index:
        yield {**common, "kind": "moved"}
    if old.picture != new.picture:
        yield {**common, "kind": "picture"}
    left, right = asdict(old.spec), asdict(new.spec)
    fields = [
        key
        for key in left
        if key not in ("series", "low", "high", "reference_lines") and left[key] != right[key]
    ]
    a, b = list(_data(old.spec)), list(_data(new.spec))
    if [(s.name, s.axis) for s in old.spec.series] != [(s.name, s.axis) for s in new.spec.series]:
        fields.append("series")
    if fields:
        yield {**common, "kind": "spec", "fields": fields}
    for row in range(max(len(a), len(b))):
        name, before = a[row] if row < len(a) else ("", [])
        label, after = b[row] if row < len(b) else ("", [])
        for col in range(max(len(before), len(after))):
            if col < min(len(before), len(after)) and before[col] == after[col]:
                continue
            labels = new.spec.labels if col < len(after) else old.spec.labels
            change: ChartChange = {
                **common,
                "kind": "value",
                "series": label or name,
                "category": labels[col],
                "column": col + 1,
            }
            if col < len(before):
                change["before"] = _reported(before[col])
            if col < len(after):
                change["after"] = _reported(after[col])
            yield change
    lines, current = old.spec.reference_lines, new.spec.reference_lines
    for index in range(max(len(lines), len(current))):
        if index < min(len(lines), len(current)) and lines[index] == current[index]:
            continue
        item: ChartChange = {**common, "kind": "reference", "column": index + 1}
        if index < len(lines):
            item["before"], item["series"] = _reported(lines[index].value), lines[index].name
        if index < len(current):
            item["after"], item["series"] = _reported(current[index].value), current[index].name
        yield item


def chart_changes(old: dict[str, Plot], new: dict[str, Plot]) -> list[ChartChange]:
    changes: list[ChartChange] = []
    for key, plot in old.items():
        if key not in new:
            changes.append({"kind": "removed", "previous_chart": plot.index, "ref": key})
    for key, plot in new.items():
        if key not in old:
            changes.append({"kind": "added", "chart": plot.index, "ref": key})
        else:
            changes.extend(_changes(old[key], plot))
    return changes


def picture_changes(old: list[str], new: list[str]) -> list[ChartChange]:
    """Even without a draft, never let changed pictures disappear into a text comparison."""
    changes: list[ChartChange] = []
    for index in range(max(len(old), len(new))):
        if index >= len(new):
            changes.append({"kind": "removed", "previous_chart": index + 1})
        elif index >= len(old):
            changes.append({"kind": "added", "chart": index + 1})
        elif old[index] != new[index]:
            changes.append({"kind": "picture", "chart": index + 1, "previous_chart": index + 1})
    return changes
