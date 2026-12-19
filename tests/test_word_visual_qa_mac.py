"""The macOS Word page check refuses bad requests before it touches Word."""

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
