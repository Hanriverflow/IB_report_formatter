"""The macOS Word page check refuses bad requests before it touches Word."""

import json
import sys
from pathlib import Path

import pytest

from scripts import word_visual_qa_mac as qa


def test_a_folder_without_documents_is_refused(tmp_path: Path) -> None:
    (tmp_path / "in").mkdir()
    (tmp_path / "in" / "~$open.docx").write_bytes(b"lock file")

    with pytest.raises(qa.WordError, match="No DOCX files found"):
        qa.run(tmp_path / "in", tmp_path / "out", 0)

    assert not (tmp_path / "out").exists()


def test_existing_evidence_is_never_overwritten(tmp_path: Path) -> None:
    (tmp_path / "in").mkdir()
    (tmp_path / "in" / "report.docx").write_bytes(b"not opened")
    (tmp_path / "out").mkdir()
    (tmp_path / "out" / "manifest.json").write_text("[]", encoding="utf-8")

    with pytest.raises(qa.WordError, match="new or empty"):
        qa.run(tmp_path / "in", tmp_path / "out", 0)

    assert (tmp_path / "out" / "manifest.json").read_text(encoding="utf-8") == "[]"


def test_another_platform_is_sent_to_the_windows_script(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    monkeypatch.setattr(sys, "platform", "win32")

    with pytest.raises(SystemExit) as stopped:
        qa.main([str(tmp_path), str(tmp_path / "out")])

    assert stopped.value.code == 2
    assert "word_visual_qa.ps1" in capsys.readouterr().err


def test_a_negative_page_count_is_refused(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    monkeypatch.setattr(sys, "platform", "darwin")

    with pytest.raises(SystemExit) as stopped:
        qa.main([str(tmp_path), str(tmp_path / "out"), "--expected-pages", "-1"])

    assert stopped.value.code == 2
    assert "zero (unspecified) or positive" in capsys.readouterr().err


@pytest.fixture
def word(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> dict[str, tuple[int, int]]:
    """Word replaced by page counts per document name; a missing name fails."""
    pages: dict[str, tuple[int, int]] = {}

    def export_pdf(source: Path, target: Path, workspace: Path) -> tuple[int, int]:
        assert workspace.is_dir()
        if source.name not in pages:
            raise qa.WordError(f"Word did not open {source.name}; it may be showing a dialog.")
        target.write_bytes(b"%PDF-1.4 stand-in")
        return pages[source.name]

    container = tmp_path / "container"
    container.mkdir()
    monkeypatch.setattr(sys, "platform", "darwin")
    monkeypatch.setattr(qa, "OFFICE_CONTAINER", container)
    monkeypatch.setattr(qa, "_osascript", lambda script, *arguments: "16.0")
    monkeypatch.setattr(qa, "export_pdf", export_pdf)
    (tmp_path / "in").mkdir()
    return pages


def _manifest(tmp_path: Path) -> list[dict[str, object]]:
    return json.loads((tmp_path / "out" / "manifest.json").read_text(encoding="utf-8"))


def test_the_manifest_gives_the_pages_of_the_pdf_and_of_word_before_the_export(
    tmp_path: Path, word: dict[str, tuple[int, int]]
) -> None:
    (tmp_path / "in" / "REPORT.DOCX").write_bytes(b"document")
    word["REPORT.DOCX"] = (3, 4)

    assert qa.main([str(tmp_path / "in"), str(tmp_path / "out"), "--expected-pages", "4"]) == 0

    (entry,) = _manifest(tmp_path)
    assert (entry["pageCountInWord"], entry["pageCount"], entry["pageCountMatches"]) == (3, 4, True)
    assert entry["fieldsUpdatedBeforeExport"] is False
    assert entry["visualReview"] == "pending"
    assert not any((tmp_path / "container").iterdir())


def test_documents_exported_before_a_failure_keep_their_entries(
    tmp_path: Path, word: dict[str, tuple[int, int]], capsys: pytest.CaptureFixture[str]
) -> None:
    (tmp_path / "in" / "a.docx").write_bytes(b"first")
    (tmp_path / "in" / "b.docx").write_bytes(b"second")
    word["a.docx"] = (2, 2)

    assert qa.main([str(tmp_path / "in"), str(tmp_path / "out")]) == 1

    assert "Word did not open b.docx" in capsys.readouterr().err
    assert [entry["source"] for entry in _manifest(tmp_path)] == ["a.docx"]
    assert not any((tmp_path / "container").iterdir())


def test_a_source_that_changes_during_the_check_fails_the_run(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, word: dict[str, tuple[int, int]]
) -> None:
    source = tmp_path / "in" / "a.docx"
    source.write_bytes(b"first")
    exported = qa.export_pdf

    def export_and_touch(source: Path, target: Path, workspace: Path) -> tuple[int, int]:
        source.write_bytes(b"changed")
        return exported(source, target, workspace)

    word["a.docx"] = (1, 1)
    monkeypatch.setattr(qa, "export_pdf", export_and_touch)

    assert qa.main([str(tmp_path / "in"), str(tmp_path / "out")]) == 1
    assert _manifest(tmp_path)[0]["sourceUnchanged"] is False


def test_an_answer_that_is_no_number_is_an_error_of_word() -> None:
    with pytest.raises(qa.WordError, match="No page count for a.docx"):
        qa._count("missing value", "a.docx")
