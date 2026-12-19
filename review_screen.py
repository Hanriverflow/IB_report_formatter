"""Offline Korean review, with the same check counts on desktop and in the plugin."""

from collections.abc import Mapping
from html import escape
from pathlib import Path
from typing import TYPE_CHECKING, Final
from urllib.parse import quote

from delivery_review import _LABELS, Readiness

if TYPE_CHECKING:
    # The runner imports this module before it reports a missing dependency as JSON;
    # data_spec loads python-docx through input_safety.
    from data_spec import Json

_HELP: Final = {
    "draft": "최종본으로 전환하기 전에 작성자 확인을 받으세요.",
    "unresolved_markers": "확인 필요 표시를 원자료와 대조하세요.",
    "mismatch": "합산 범위와 표시 단위를 원자료에서 확인하세요.",
    "not_a_sum": "더할 수 있는 금액과 합계 행의 범위를 확인하세요.",
    "unreadable": "숫자 형식과 통화를 확인하세요.",
    "required_items": "누락된 필수 항목을 원고에 보완하세요.",
    "locked_text": "확정 문구가 바뀌거나 빠졌는지 확인하세요.",
    "identifier_shapes": "등록번호가 포함된 위치와 전달 범위를 확인하세요.",
    "photo_location": "사진의 위치정보가 외부에 노출되지 않는지 확인하세요.",
    "local_links": "받는 사람이 접근할 수 없는 로컬 링크를 확인하세요.",
    "term_conflicts": "조건 변수와 검산식을 대조하세요.",
    "content_check_errors": "완료되지 않은 검사를 다시 실행하세요.",
}

_CSS: Final = """
:root{color-scheme:light dark;--paper:#fff;--bg:#f2f5f7;--ink:#112f42;--soft:#516775;
--line:#d9e2e6;--tone:#076963;--hint:#e4f3ee;--bar:#113749}
@media(prefers-color-scheme:dark){:root{--paper:#172a36;--bg:#0d1b24;--ink:#edf4f7;
--soft:#b5c9d4;--line:#355061;--tone:#78dbcb;--hint:#183e40;--bar:#163948}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);
font:15px/1.6 'Segoe UI','Malgun Gothic',sans-serif;word-break:keep-all;overflow-wrap:anywhere}
main{max-width:940px;margin:auto;padding:36px 28px}
header,footer,.row,.banner{display:flex;align-items:center;justify-content:space-between;gap:14px}
header{border-bottom:2px solid var(--ink);padding-bottom:14px;margin-bottom:24px}
header b{letter-spacing:.1em}small,footer,p{color:var(--soft)}small{font-size:13px}
.banner{border-left:5px solid var(--tone);padding:24px;background:var(--hint)}
.hold{--tone:#a33719;--hint:#fff0e7}
@media(prefers-color-scheme:dark){.hold{--tone:#ffb08d;--hint:#442b23}}
h1{font-size:30px;letter-spacing:-.05em;color:var(--tone);margin:0}p{margin:4px 0 0}
h2{font-size:19px;letter-spacing:-.04em;margin:0 0 12px}
a{color:white;background:var(--bar);text-decoration:none;white-space:nowrap;padding:12px 18px;
border-radius:6px;border:1px solid #6a8ca1;font-weight:600}a:hover{background:#22556d}
a:focus-visible{outline:3px solid #de8126;outline-offset:4px}
section{margin-top:22px;border:1px solid var(--line);background:var(--paper);padding:22px 24px}
.row{border-top:1px solid var(--line);padding:13px 0}.row:last-child{padding-bottom:2px}
.row strong{white-space:nowrap;color:var(--tone);font-variant-numeric:tabular-nums}
.row small{display:block;margin-top:3px}.grid{display:grid;grid-template-columns:1fr 1fr;gap:20px}
footer{font-size:13px;padding:22px 0}.note{color:var(--soft);padding:5px 0}
@media(max-width:660px){main{padding:22px 15px}.grid{display:block}.banner,footer{align-items:flex-start;
flex-direction:column}section,.banner{padding:18px}h1{font-size:26px}.row{gap:9px}}
@media print{body{background:white;color:black}main{padding:0}section,.row{break-inside:avoid}a{display:none}}
"""


def _row(label: str, value: str, note: str = "") -> str:
    hint = f"<small>{escape(note)}</small>" if note else ""
    return (
        f'<div class="row"><div>{escape(label)}{hint}</div><strong>{escape(value)}</strong></div>'
    )


def _section(title: str, entries: list[str]) -> str:
    return f"<section><h2>{escape(title)}</h2>{''.join(entries)}</section>"


def _metric(stats: "Mapping[str, Json]", name: str) -> str:
    entry = stats.get(name)
    if not isinstance(entry, dict):
        return "미요청"
    if entry.get("status") in ("checked", "matched", "compared"):
        return f"{entry.get('checked', 0)}개 대조"
    return {
        "failed": "검사 실패",
        "mismatch": "불일치",
        "not_declared": "미지정",
    }.get(str(entry.get("status")), "미요청")


def _page(status: str, caption: str, sections: str, file: str = "") -> str:
    hold = status != "review_required"
    title = {"hold": "제출 보류", "review_required": "최종 검토 필요"}.get(status, "생성 실패")
    button = ""
    if file and Path(file).suffix.lower() == ".docx":
        href = quote(Path(file).name, safe="")
        button = f'<a href="./{href}" download>Word 문서 받기 ↓</a>'
    return f"""<!doctype html><html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'">
<title>문서 검토 · {title}</title><style>{_CSS}</style></head>
<body><main class="{"hold" if hold else ""}">
<header><b>IB　/　문서 검토</b><small>내부 검토용</small></header>
<div class="banner"><div><h1>{title}</h1><p>{escape(caption)}</p></div>{button}</div>
{sections}<footer><span>자동 검사는 제출 승인이 아닙니다.</span>
<span>검토 기록과 원자료는 외부에 보내지 마세요.</span></footer></main></body></html>"""


def screen(
    readiness: Readiness, file: str, *, external: bool, stats: "Mapping[str, Json] | None" = None
) -> str:
    """Use only aggregate counts and safe computed messages, not document excerpts."""
    checks = stats or {}
    blockers = [
        _row(_LABELS[key], f"{count}건", _HELP[key]) for key, count in readiness["blockers"].items()
    ]
    lines = readiness["summary"].splitlines()
    coordinates = [s.strip() for s in lines if s.startswith("  표 ")]
    warnings = [s[4:] for s in lines if s.startswith("검토: ")]
    total = next(
        (s.split(" · ")[0].removeprefix("합계 검산 ") for s in lines if s.startswith("합계 검산 ")),
        "미수행",
    )
    status = readiness["status"]
    items = [
        _row("Word 구조", "실패" if status == "failed" else "통과"),
        _row("합계 검산", total),
        _row("기준값", _metric(checks, "expected_terms")),
        _row("확정 문구", _metric(checks, "locked_text")),
        _row("필수 항목", _metric(checks, "required_items")),
        _row("실제 페이지", "미검토"),
    ]
    alerts = [_row(s, "확인") for s in coordinates + warnings]
    alerts.append(_row("원자료와 본문", "직접 확인", "단위·기준일과 근거가 일치하는지 확인하세요."))
    if external:
        alerts.append(_row("외부용 사본", "범위 확인", "조건 태그와 계산 속성만 제외됩니다."))
    urgent = _section("제출 전 해결할 항목", blockers) if blockers else ""
    sections = urgent + '<div class="grid">' + _section("검증 현황", items)
    sections += _section("추가 확인", alerts) + "</div>"
    copy = "외부용 사본" if external else "내부 검토본"
    return _page(status, f"{copy} · 원자료와 실제 페이지를 확인하세요.", sections, file)


def revision_screen(status: str, summary: str) -> str:
    """Review summaries are computed from counts and locations, never raw Word text."""
    rows = [f'<div class="row">{escape(s)}</div>' for s in summary.splitlines()[1:-1]]
    return _page(
        status, "수정 이력 · 변경 범위와 페이지를 대조하세요.", _section("변경 검토", rows)
    )


def save_screen(path: Path, html: str) -> None:
    with path.open("x", encoding="utf-8") as stream:
        stream.write(html)
