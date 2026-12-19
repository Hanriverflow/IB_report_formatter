"""A successful conversion is not permission to submit a report."""

import json
import sys
from pathlib import Path

import pytest

from scripts.agent_render import render_document
from tests.test_identifier_shapes import not_corporate
from tests.test_photo_location import PHOTO
from tools import portable_launcher

CASE = """---
profile: ib-memo
status: final
company: 가상회사
analyst: 가상팀
tables:
  - type: financial
    columns: [text, money, money]
    total_rows: [3]
---
주선수수료 [확인 필요: 회신]

|구분|국내|기타|
|---|---|---|
|가|190|EUR 10|
|나|110|EUR 20|
|합계|330|EUR 30|
"""


def test_failed_optional_checks_and_missing_items_hold_even_final_docx(tmp_path: Path) -> None:
    source = tmp_path / "case.md"
    source.write_text(CASE, "utf-8")
    required = tmp_path / "required.json"
    required.write_text('{"required":["담보","자금 용도"]}', "utf-8")
    locked = tmp_path / "signed.txt"
    locked.write_text("기존 합의 조건을 변경하지 않습니다.", "utf-8")
    result = render_document(
        str(source),
        str(tmp_path / "out"),
        document_checks=str(required),
        locked_text=str(locked),
        previous_docx=str(tmp_path / "missing.docx"),
        external=True,
    )
    assert result["ok"] and result["status"] == "ready_for_review"
    review = result["delivery_readiness"]
    assert review["status"] == "hold"
    assert review["blockers"] == {
        "unresolved_markers": 1,
        "mismatch": 1,
        "unreadable": 1,
        "locked_text": 1,
        "required_items": 2,
        "content_check_errors": 1,
    }
    text = (tmp_path / "out" / "review.txt").read_text("utf-8")
    assert text.strip() == review["summary"]
    assert "제출 보류" in text and "필수 항목 누락 2건" in text and "합계 검산 1칸" in text
    assert "표 1" in text and "3행 2열" in text


def test_clean_draft_and_failure_never_claim_approval(tmp_path: Path) -> None:
    source = tmp_path / "case.md"
    source.write_text("---\nprofile: plain\n---\n본문입니다.", "utf-8")
    clean = render_document(str(source), str(tmp_path / "clean"))["delivery_readiness"]
    assert clean["status"] == "review_required" and clean["blockers"] == {}
    assert "합계 검산 0칸" in clean["summary"] and "페이지 미검토" in clean["summary"]
    assert "원자료" in clean["summary"] and "미요청" in clean["summary"]
    source.write_text("---\nprofile: plain\nstatus: draft\n---\n초안입니다.", "utf-8")
    draft = render_document(str(source), str(tmp_path / "draft"))["delivery_readiness"]
    assert draft["status"] == "hold" and draft["blockers"]["draft"] == 1
    source.write_text("오류[^9]", "utf-8")
    failed = render_document(str(source), str(tmp_path / "failed"))
    assert not failed["ok"] and failed["delivery_readiness"]["status"] == "failed"
    assert not (tmp_path / "failed" / "review.txt").exists()


def test_sensitive_evidence_is_not_reprinted_in_summary(tmp_path: Path) -> None:
    source = tmp_path / "case.md"
    number = not_corporate("900101", "1")
    (tmp_path / "located.jpg").write_bytes(PHOTO)
    source.write_text(
        f"---\nprofile: plain\n---\n담당자 {number}\n\n![현장](located.jpg)\n\n"
        "[근거](./private-model.xlsx) [웹](https://example.org)\n",
        "utf-8",
    )
    result = render_document(str(source), str(tmp_path / "out"), external=True)
    review = result["delivery_readiness"]
    assert result["ok"] and review["status"] == "hold"
    assert review["blockers"] == {"identifier_shapes": 1, "photo_location": 1, "local_links": 1}
    for private in (number, "located.jpg", "private-model", str(tmp_path)):
        assert private not in json.dumps(review, ensure_ascii=False)


def test_portable_review_distinguishes_saved_from_submittable(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "case.md"
    source.write_text(CASE, "utf-8")
    report = tmp_path / "portable.json"
    output = tmp_path / "out"
    argv = ["portable", "--convert", str(source), "--output-dir", str(output)]
    monkeypatch.setattr(sys, "argv", [*argv, "--result-json", str(report)])
    assert portable_launcher.main() == 0
    result = json.loads(report.read_text("utf-8"))
    assert result["ok"] and list(output.iterdir()) == [Path(result["saved_path"])]
    assert result["delivery_readiness"]["blockers"] == {
        "unresolved_markers": 1,
        "mismatch": 1,
        "unreadable": 1,
    }


def test_a_conversion_without_a_window_needs_no_tkinter(tmp_path: Path) -> None:
    """2026-12-20 review: the launcher loaded tkinter at import, also for --convert."""
    import subprocess
    import sys

    root = Path(__file__).resolve().parents[1]
    result = tmp_path / "result.json"
    script = (
        "import sys; sys.modules['tkinter'] = None; "
        f"sys.argv = ['launcher', '--convert', {str(root / 'samples/profiles/ib-memo.md')!r}, "
        f"'--output-dir', {str(tmp_path / 'out')!r}, '--result-json', {str(result)!r}]; "
        f"sys.path.insert(0, {str(root)!r}); "
        "from tools import portable_launcher; raise SystemExit(portable_launcher.main())"
    )
    done = subprocess.run(
        [sys.executable, "-c", script], capture_output=True, text=True, check=False
    )
    assert done.returncode == 0, done.stderr[-400:]
    assert json.loads(result.read_text("utf-8"))["ok"] is True


def test_a_failed_stored_check_holds_the_document(tmp_path: Path) -> None:
    """2026-12-20 review: nothing failed when failed checks were left out of the count."""
    from delivery_review import summarise

    source = tmp_path / "case.md"
    source.write_text("---\nprofile: plain\n---\n본문입니다.\n", "utf-8")
    result = render_document(str(source), str(tmp_path / "out"))
    assert result["ok"] and summarise(result)["blockers"] == {}
    result["audit"]["terms"] = {"failed_checks": [{"relation": "a = b"}]}
    review = summarise(result)
    assert review["status"] == "hold" and review["blockers"] == {"term_conflicts": 1}
