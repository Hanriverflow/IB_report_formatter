"""Purpose-specific, deterministic layout advice and optional decision blocks."""

import re
from dataclasses import dataclass
from hashlib import sha256
from pathlib import Path
from typing import Final

from data_spec import DataError, Json
from input_safety import read_input_file
from revision_inputs import json_value

PURPOSES: Final = {
    "dcm": ("회사채 발행 검토", "발행 목적 · 만기 구조 · 조달 대안"),
    "credit": ("여신 심사", "자금 용도 · 상환 재원 · 담보와 승인 조건"),
    "pf": ("부동산 PF 검토", "인허가 · 사업수지 · 분양 및 회수 위험"),
    "securitization": ("유동화 검토", "기초자산 · 현금흐름 · 신용보강"),
    "acquisition": ("인수금융 검토", "인수가격 · 자금 조달 · 차입 부담"),
    "executive": ("경영진 보고", "핵심 결론 · 주요 쟁점 · 결정 요청"),
    "proposal": ("고객 제안", "제안 범위 · 전제조건 · 기관 승인 고지"),
    "performance": ("실적 점검", "매출 변화 · 수익성 · 후속 조치"),
    "investment": ("투자 심의", "기대 수익 · 손실 가능성 · 회수 계획"),
    "company": ("기업 분석", "사업 구조 · 경쟁력 · 재무 위험"),
}


@dataclass(frozen=True, slots=True)
class Layout:
    purpose: str
    pages: int
    profile: str
    cover: bool
    toc: bool
    disclaimer: bool
    advice: str


def recommend(purpose: str, pages: int) -> Layout:
    if purpose not in PURPOSES or type(pages) is not int or not 1 <= pages <= 500:
        raise DataError("등록된 목적과 예상 분량 1~500쪽을 지정하세요.")
    proposal = purpose == "proposal"
    cover = proposal or pages >= 6
    toc = pages >= 6
    summary = (
        "표지와 기관 고지" if proposal else "제목과 결정 요청" if pages <= 2 else "요약과 본문"
    )
    if toc:
        summary = "표지·목차·요약·본문" + ("과 부록" if pages > 15 else "")
        if proposal:
            summary += " · 기관 고지"
    return Layout(
        purpose,
        pages,
        "ib-report" if cover else "ib-memo",
        cover,
        toc,
        proposal,
        f"{PURPOSES[purpose][0]} · {summary} | {PURPOSES[purpose][1]}",
    )


def _line(raw: Json, name: str) -> str:
    if (
        not isinstance(raw, str)
        or not 1 <= len(raw) <= 220
        or not raw.strip()
        or not raw.isprintable()
        or any(x in raw for x in ("|", "\\", "`", "<", ">", "{{", "}}", "![", "](", "[^"))
    ):
        raise DataError(f"{name}: 마크다운 구문 없는 한 줄 텍스트를 입력하세요.")
    return raw.strip()


def _items(value: Json, key: str, width: int) -> tuple[tuple[str, ...], ...]:
    if not isinstance(value, list) or not 1 <= len(value) <= 20:
        raise DataError(f"{key}: 1~20행이 필요합니다.")
    result = []
    for item in value:
        if not isinstance(item, list) or len(item) != width:
            raise DataError(f"{key}: 각 행은 {width}칸이어야 합니다.")
        result.append(tuple(_line(cell, key) for cell in item))
    return tuple(result)


@dataclass(frozen=True, slots=True)
class Presentation:
    layout: Layout
    basis: str
    request: str
    conclusion: str
    metrics: tuple[str, ...]
    paired: bool
    blocks: tuple[tuple[str, tuple[tuple[str, ...], ...]], ...]
    digest: str


def read_presentation(path: Path, available: set[str]) -> Presentation:
    blob = read_input_file(path)
    if len(blob) > 256 * 1024:
        raise DataError("보고서 구성 파일은 256 KiB 이하여야 합니다.")
    raw = json_value(blob)
    required = {"purpose", "pages", "basis", "request", "metrics"}
    optional = {"conclusion", "paired", *BLOCKS}
    if not isinstance(raw, dict) or set(raw) - optional != required:
        raise DataError("보고서 구성 필드가 빠졌거나 지원하지 않는 필드가 있습니다.")
    pages, paired = raw["pages"], raw.get("paired", False)
    if type(pages) is not int or type(paired) is not bool:
        raise DataError("pages는 정수, paired는 참 또는 거짓을 지정하세요.")
    basis = _line(raw["basis"], "basis")
    if basis not in ("연결", "별도", "거래 기준", "미확정"):
        raise DataError("basis: 연결·별도·거래 기준·미확정 중 하나를 명시하세요.")
    metrics = raw["metrics"]
    if not isinstance(metrics, list) or not 3 <= len(metrics) <= 5:
        raise DataError("핵심 지표를 3~5개 지정하세요.")
    keys = tuple(_line(key, "metrics") for key in metrics)
    if len(set(keys)) != len(keys) or set(keys) - available:
        raise DataError("중복되거나 원자료에서 확인할 수 없는 지표입니다.")
    return Presentation(
        recommend(_line(raw["purpose"], "purpose"), pages),
        basis,
        _line(raw["request"], "request"),
        _line(raw["conclusion"], "conclusion") if "conclusion" in raw else "",
        keys,
        paired,
        tuple(
            (name, _items(raw[name], name, len(headers)))
            for name, (_, headers) in BLOCKS.items()
            if name in raw
        ),
        sha256(blob).hexdigest(),
    )


_MARKS: Final = re.compile(r"[$*_^~]|@(?=(?:tbl|fig)-)", re.IGNORECASE)


def literal(text: str) -> str:
    """Escape what the engine would still read as Markdown in accepted plain text.

    `_line` and the brief's public names refuse most syntax; `$`, `*`, `_`, `^`,
    `~` and a cross-reference mark pass them and must reach Word as written.
    """
    return _MARKS.sub(lambda match: "\\" + match[0], text)


def pipe(rows: list[tuple[str, ...]]) -> str:
    header = rows[0]
    lines = [header, ("---",) * len(header), *rows[1:]]
    return "\n".join("| " + " | ".join(row) + " |" for row in lines)


BLOCKS: Final = {
    "conditions": ("주요 거래조건", ("항목", "조건", "근거")),
    "risks": ("주요 위험과 대응", ("위험 요인", "영향", "대응 방안")),
    "checklist": ("승인 및 선행조건", ("조건", "상태", "확인 근거")),
    "scenarios": ("시나리오 비교", ("지표와 단위", "기준", "낙관", "비관")),
    "changes": ("변경 전후", ("항목", "변경 전", "변경 후", "사유")),
    "appendix": ("부록 · 근거자료", ("자료", "기준일", "확인 범위")),
}
