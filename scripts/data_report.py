"""Prepare a data-backed IB memo and run the existing strict Word authoring workflow."""

import argparse
import json
import sys
from collections.abc import Sequence
from pathlib import Path
from typing import TypedDict

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from data_evidence import prepare
from data_spec import DataError
from delivery_review import Readiness
from scripts.agent_render import render_document


class Outcome(TypedDict):
    ok: bool
    document: str
    delivery_readiness: Readiness
    summary_paragraphs: int
    formulas: int
    compared: int
    cached_formulas: int


def generate(
    source: Path,
    destination: Path,
    *,
    workbook: Path | None = None,
    external: bool = False,
    presentation: Path | None = None,
    institution: Path | None = None,
    document_checks: Path | None = None,
) -> Outcome:
    """Produce one new job with private trace and a separately reviewed DOCX."""
    destination = destination.resolve()
    for path in (source, workbook, presentation, institution, document_checks):
        if path is not None and path.resolve().is_relative_to(destination):
            raise DataError("입력 파일과 결과 폴더를 분리하세요.")
    prepared = prepare(source, workbook, presentation=presentation, institution=institution)
    baseline = prepared.save(destination)
    result = render_document(
        str(destination / "draft.md"),
        str(destination / "render"),
        expected_terms=str(baseline) if baseline is not None else None,
        locked_text=str(destination / "summary.txt"),
        document_checks=str(document_checks) if document_checks else None,
        external=external,
    )
    if not result["ok"]:
        raise DataError(f"Word 생성 실패({result['stage']}). 내부 render/result.json을 확인하세요.")
    locked = result["locked_text"]
    if (
        locked["status"] != "checked"
        or locked["findings"]
        or locked["checked"] != len(prepared.document.statements)
    ):
        raise DataError("저장된 Word의 요약과 근거 문장이 일치하지 않습니다. 제출을 보류하세요.")
    outcome: Outcome = {
        "ok": True,
        "document": result["output"]["path"],
        "delivery_readiness": result["delivery_readiness"],
        "summary_paragraphs": locked["checked"],
        "formulas": len(prepared.calculation.checks),
        "compared": len(prepared.calculation.compared),
        "cached_formulas": len(prepared.book.cached),
    }
    review = outcome["delivery_readiness"]["summary"]
    with (destination / "review.txt").open("x", encoding="utf-8", newline="\n") as stream:
        stream.write(
            f"명세 대조 {outcome['compared']}개 · 산식 검산 {outcome['formulas']}개 · "
            f"Word 요약·설명 대조 {outcome['summary_paragraphs']}문단\n"
        )
        if outcome["cached_formulas"]:
            stream.write(
                f"Excel 저장 수식값 {outcome['cached_formulas']}개 사용 · 재계산하지 않음\n"
            )
        if prepared.presentation:
            stream.write(f"배치 추천: {prepared.presentation.layout.advice}\n")
        stream.write(f"\nWord 변환 검사 (기준값은 위 명세 대조와 같은 항목)\n{review}\n")
    return outcome


def main(argv: Sequence[str] | None = None) -> int:
    """Print only the output location and check counts, not source data."""
    parser = argparse.ArgumentParser(description=__doc__, allow_abbrev=False)
    parser.add_argument("source", type=Path, help="원자료 명세 JSON")
    parser.add_argument("--workbook", type=Path, help="직접 지정한 Excel 파일(.xlsx)")
    parser.add_argument("--presentation", type=Path, help="보고 목적·예상 분량·검토 블록 JSON")
    parser.add_argument("--institution", type=Path, help="기관별 디자인·고지 YAML")
    parser.add_argument("--document-checks", type=Path, help="필수 문구·용어 검사 JSON")
    parser.add_argument("--output-dir", type=Path, required=True, help="새 결과 폴더")
    parser.add_argument("--external", action="store_true", help="조건 태그·산식 없는 Word 사본")
    args = parser.parse_args(argv)
    try:
        outcome = generate(
            args.source,
            args.output_dir,
            workbook=args.workbook,
            external=args.external,
            presentation=args.presentation,
            institution=args.institution,
            document_checks=args.document_checks,
        )
    except (OSError, ValueError) as exc:
        print(json.dumps({"ok": False, "status": "failed", "message": str(exc)}))
        return 1
    print(json.dumps(outcome))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
