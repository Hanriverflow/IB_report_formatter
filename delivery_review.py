"""Summarise existing checks without quoting the document or authorising delivery."""

from collections.abc import Mapping
from typing import TYPE_CHECKING, Any, Final, Literal, TypedDict

if TYPE_CHECKING:
    from docx.document import Document as DocxDocument

    from document_model import DocumentModel


class Readiness(TypedDict):
    status: Literal["failed", "hold", "review_required"]
    blockers: dict[str, int]
    summary: str


_LABELS: Final = {
    "draft": "초안 표시",
    "unresolved_markers": "미확정 표시",
    "mismatch": "합계 불일치",
    "unreadable": "검산 불가 칸",
    "not_a_sum": "검산 불가 행",
    "locked_text": "확정 문구 누락·미검사",
    "required_items": "필수 항목 누락",
    "identifier_shapes": "등록번호 확인 필요",
    "photo_location": "사진 위치정보",
    "local_links": "로컬 파일 링크",
    "content_check_errors": "검사 실행 실패",
    "term_conflicts": "조건값 불일치·누락",
}
_GPS: Final = "Image with location data (EXIF GPS):"


def collect_checks(
    document: "DocxDocument", model: "DocumentModel", result: dict[str, Any]
) -> None:
    """Isolate each advisory check so a failure is visible, not a clean result."""
    from docx.opc.constants import RELATIONSHIP_TYPE as RT

    import content_checks
    from document_profiles import table_totals

    names = ["unresolved_markers", "identifier_shapes", "abbreviation_reuse", "fonts_used"]
    if model.parsed_profile == "office-letter":
        names.append("office_notation")
    for name in [*names, "table_totals", "local_links"]:
        try:
            if name == "table_totals":
                result[name], result["table_totals_checked"] = table_totals(model)
            elif name == "local_links":
                result[name] = sum(
                    1
                    for part in document.part.package.iter_parts()
                    for rel in part.rels.values()
                    if rel.is_external
                    and rel.reltype == RT.HYPERLINK
                    and not rel.target_ref.lower().startswith(("https:", "http:", "mailto:", "#"))
                )
            else:
                result[name] = getattr(content_checks, name)(document)
        except Exception as exc:
            result["content_check_errors"].append(
                {"check": name, "code": type(exc).__name__, "message": str(exc)}
            )


def summarise(result: Mapping[str, Any]) -> Readiness:
    """Use only counts and coordinates; never repeat values, paths or error messages."""
    if not result["ok"]:
        return {"status": "failed", "blockers": {}, "summary": "제출 불가 · 변환 또는 검사 실패"}
    totals = result.get("table_totals", [])
    warnings = result["render_warnings"]
    audit = result["audit"]
    terms = audit.get("terms", {})
    gps = sum(warning.startswith(_GPS) for warning in warnings)
    counts = {
        "draft": int(result["draft"]),
        "unresolved_markers": len(result.get("unresolved_markers", [])),
        **{
            kind: sum(item["kind"] == kind for item in totals)
            for kind in ("mismatch", "unreadable", "not_a_sum")
        },
        "locked_text": len(result.get("locked_text", {}).get("findings", [])),
        "required_items": len(result.get("required_items", {}).get("findings", [])),
        "identifier_shapes": len(result.get("identifier_shapes", [])),
        "photo_location": gps,
        "local_links": result.get("local_links", 0),
        "content_check_errors": len(result["content_check_errors"]),
        "term_conflicts": sum(
            len(terms.get(key, [])) for key in ("mismatched", "changed", "missing", "failed_checks")
        ),
    }
    blockers = {key: count for key, count in counts.items() if count}
    title = "제출 보류" if blockers else "최종 검토 필요"
    copy = "외부용 사본" if result["external"] else "내부 검토본"
    lines = [f"{title} · {copy} · 구조 검사 통과"]
    lines.extend(f"- {_LABELS[key]} {count}건" for key, count in blockers.items())
    for item in totals[:10]:
        place = f"표 {item['table']} · 본문 {item['row']}행"
        if item["column"] is not None:
            place += f" {item['column']}열"
        lines.append(f"  {place}: {_LABELS[item['kind']]}")
    if len(totals) > 10:
        lines.append(f"  그 외 {len(totals) - 10}건")
    optional = {
        "렌더링 경고": len(warnings) - gps,
        "구조 경고": len(audit["warnings"]),
        "잠정 조건": len(terms.get("indicative", [])),
        "용어 혼용": len(result.get("term_variants", {}).get("findings", [])),
        "변경 구간": len(result.get("text_changes", {}).get("changes", [])),
        "표기·문체": sum(
            len(result.get(key, []))
            for key in ("office_notation", "abbreviation_reuse", "prose_style")
        ),
    }
    lines.extend(f"검토: {key} {count}건" for key, count in optional.items() if count)
    checked = result.get("table_totals_checked", 0)
    terms_checked = result.get("expected_terms", {}).get("checked", 0)
    baseline = f"기준값 {terms_checked}개 대조" if terms_checked else "기준값 미요청 또는 비어 있음"
    lines.append(f"합계 검산 {checked}칸 · {baseline}")
    lines.append("원자료·본문 대조 필요 · 실제 Word 페이지 미검토 · 자동 승인 아님")
    if result["external"]:
        lines.append("조건 태그·계산 속성 제외. 본문과 사진은 그대로이며 검토 자료는 내부용입니다.")
    return {
        "status": "hold" if blockers else "review_required",
        "blockers": blockers,
        "summary": "\n".join(lines),
    }


def review_conversion(
    document: "DocxDocument", model: "DocumentModel", warnings: list[str], *, external: bool
) -> Readiness:
    """Use the same checks for the standalone converter, without retaining document excerpts."""
    from docx_audit import audit_to_dict, inspect_document, inspect_terms

    audit = inspect_document(document)
    result: dict[str, Any] = {
        "ok": not audit.issues,
        "audit": audit_to_dict(audit, inspect_terms(document)),
        "draft": model.metadata.extra.get("status") == "draft",
        "external": external,
        "render_warnings": warnings,
        "content_check_errors": [],
    }
    collect_checks(document, model, result)
    return summarise(result)
