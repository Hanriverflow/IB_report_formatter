"""Read-only comparison of two successful renders, or a first review baseline."""

import json
from dataclasses import dataclass
from hashlib import sha256
from pathlib import Path
from typing import Final, TypedDict

from content_checks import mask_identifiers, text_changes
from input_safety import read_input_file
from revision_charts import ChartChange, chart_changes, picture_changes, pictures, plots
from revision_history import History
from revision_inputs import Edition, edition, json_value
from revision_pages import PageReview, page_review
from revision_scope import Violation, body, violations
from revision_sources import EvidenceError, Impact, impact, mapping
from revision_tables import table_changes


@dataclass(frozen=True, slots=True)
class Material:
    path: Path
    draft: Path | None = None
    manifest: Path | None = None


@dataclass(frozen=True, slots=True)
class Request:
    current: Material
    previous: Material | None = None
    policy: Path | None = None


class ReviewResult(TypedDict):
    ok: bool
    status: str
    directory: str
    summary: str


_PAGE_LABELS: Final = {
    "blank_body": "빈 본문",
    "sparse_body": "본문 적음",
    "trailing_heading": "끝에 남은 제목",
    "table_continuation": "표 분할",
    "separated_source": "표와 출처 분리",
    "unexpected_count": "예상 쪽수 차이",
    "page_growth": "이전 대비 쪽수 증가",
}


def _page_lines(pages: PageReview) -> list[str]:
    if pages["status"] == "not_requested":
        return ["Word 페이지 자동 점검 미요청"]
    status = "쪽수만 확인" if pages["status"] == "count_only" else "자동 점검"
    return [
        f"Word {pages['pages']}쪽 · {status}",
        *(f"- {item['page']}쪽: {_PAGE_LABELS[item['kind']]}" for item in pages["findings"]),
    ]


def _chart_diff(previous: Edition, current: Edition) -> tuple[str, list[ChartChange]]:
    old, new = pictures(previous.document), pictures(current.document)
    if previous.model is None or current.model is None:
        return "pictures_only", picture_changes(old, new)
    return "compared", chart_changes(plots(previous.model, old), plots(current.model, new))


def review(request: Request, history: History) -> ReviewResult:
    """Write a separate, private report. A completed review is never an approval."""
    new = request.current
    current = edition(new.path, new.draft)
    old = request.previous
    previous = edition(old.path, old.draft) if old is not None else None
    identity = history.identity(previous, current)
    prior_pages = (
        page_review(old.manifest, previous.digest) if old is not None and previous else None
    )
    pages = page_review(new.manifest, current.digest, prior_pages["pages"] if prior_pages else None)
    comparison = "compared" if previous is not None else "baseline"
    chart_status = "baseline"
    charts: list[ChartChange] = []
    tables = []
    text = []
    sources: Impact | None = None
    scope: list[Violation] = []
    policy_hash = None
    if previous is None and request.policy is not None:
        raise EvidenceError("수정 규칙 검토에는 이전 문서가 필요합니다.")
    if previous is not None:
        text = text_changes(previous.document, current.document)
        before, after = body(previous.document), body(current.document)
        tables = table_changes(before.tables, after.tables)
        chart_status, charts = _chart_diff(previous, current)
        if previous.evidence and current.evidence:
            sources = impact(previous.evidence, current.evidence)
        if request.policy is not None:
            raw = read_input_file(request.policy)
            policy_hash = sha256(raw).hexdigest()
            changed = {c["chart"] for c in charts if "chart" in c}
            scope = violations((before, after), mapping(json_value(raw)), changed)
    lines = []
    blockers = []
    if current.readiness == "hold":
        blockers.append("작성 단계 보류")
    if current.readiness == "unavailable":
        lines.append("작성 단계 검사 기록 없음")
    if previous is None:
        lines.append("기준본 등록 · 변경 비교 미수행")
    else:
        cells = sum(change["kind"] == "cell" for change in tables)
        lines.append(f"문구 {len(text)}구간 · 표 구조 {len(tables) - cells}건 · 셀 {cells}칸")
        for cell in tables[:10]:
            if cell["kind"] == "cell":
                row = cell.get("row", cell.get("previous_row"))
                col = cell.get("column", cell.get("previous_column"))
                lines.append(f"- 표 {cell['table']} · {row}행 {col}열 (머리행 포함)")
        if chart_status == "pictures_only":
            lines.append(f"차트 그림 변경 {len(charts)}건 · 원고 수치 미비교")
        else:
            values = sum(entry["kind"] in ("value", "reference") for entry in charts)
            images = sum(entry["kind"] == "picture" for entry in charts)
            lines.append(
                f"차트 수치 {values}건 · 그림 {images}건 · 구성 {len(charts) - images - values}건"
            )
            for point in charts[:10]:
                if point["kind"] in ("value", "reference"):
                    lines.append(f"- 차트 {point['chart']} · {point['column']}번째 항목")
        if sources is None:
            lines.append("원자료 영향 미비교")
        else:
            lines.append(
                f"입력 변경 {len(sources['changed_inputs'])}건 · 영향 지표 {len(sources['affected'])}개"
                f" · 표시값 변경 {len(sources['changed_display'])}개"
            )
            if "legacy_unbound" in sources["bindings"]:
                lines.append("이전 형식 근거 포함 · 원고와 근거의 해시 연결 미확인")
        if request.policy is None:
            lines.append("수정 범위·확정 문구 검사 미요청")
        elif scope:
            blockers.append(f"수정 규칙 위반 {len(scope)}건")
            for issue in scope[:10]:
                if "rule" in issue:
                    lines.append(f"- 확정 문구 {issue['rule']}번 확인")
                elif "section" in issue:
                    lines.append(f"- 수정 허용 밖 · {issue['section']}번 구역")
                elif "part" in issue:
                    lines.append(f"- 수정 허용 밖 · {issue['part']}")
                else:
                    lines.append("- 제목 구조 변경")
        else:
            lines.append("지정한 수정 규칙 위반 없음")
    page_holds = sum(
        item["kind"] in ("blank_body", "trailing_heading", "separated_source", "unexpected_count")
        for item in pages["findings"]
    )
    if page_holds:
        blockers.append(f"페이지 확인 필요 {page_holds}건")
    lines.extend(_page_lines(pages))
    status = "hold" if blockers else "review_required"
    heading = "제출 보류" if blockers else "최종 검토 필요"
    summary = "\n".join([heading, *blockers, *lines, "사람의 페이지 검토·승인과 별개입니다."])
    report = {
        "history": identity,
        "status": status,
        "blockers": blockers,
        "render_readiness": current.readiness,
        "comparison": comparison,
        "text_changes": text,
        "table_changes": tables,
        "chart_changes": {"status": chart_status, "changes": charts},
        "source_impact": {
            "status": "compared" if sources else "unavailable",
            "details": sources,
        },
        "scope": {
            "status": "checked" if request.policy else "not_requested",
            "sha256": policy_hash,
            "violations": scope,
        },
        "previous_pages": prior_pages,
        "pages": pages,
        "visual_review": "not_performed",
    }
    # Only human-authored strings are masked. Hashes are identities, never excerpts.
    for key in ("text_changes", "table_changes", "chart_changes", "source_impact"):
        report[key] = mask_identifiers(report[key])
    output = history.save(json.dumps(report, ensure_ascii=False, indent=2), summary, status)
    return {"ok": True, "status": status, "directory": str(output), "summary": summary}
