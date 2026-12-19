"""A distribution folder must contain only the exact, reviewed external bytes."""

import json
from hashlib import sha256
from pathlib import Path

import pytest

from reviewed_copy import candidates, publish_local
from revision_sources import EvidenceError
from scripts.agent_render import render_document


def evidence(tmp_path: Path, *, external: bool = True, line: str = "외부용 가상 자료") -> Path:
    draft = tmp_path / "input.md"
    draft.write_text("---\nprofile: ib-memo\n---\n" + line, "utf-8")
    result = render_document(str(draft), str(tmp_path / "job"), external=external)
    assert result["ok"]
    digest = result["output"]["sha256"]
    page = tmp_path / "document-page-001.png"
    page.write_bytes(b"\x89PNG\r\n\x1a\n" + b"test page")
    pdf = tmp_path / "document.pdf"
    pdf.write_bytes(b"%PDF-1.7\n%mocked test data\n%%EOF\n")
    record = {
        "sourceSha256": digest,
        "resultSha256": sha256((tmp_path / "job/result.json").read_bytes()).hexdigest(),
        "sourceSha256After": digest,
        "sourceUnchanged": True,
        "pageCount": 1,
        "expectedPages": 1,
        "pdfSha256": sha256(pdf.read_bytes()).hexdigest(),
        "pages": [
            {
                "page": 1,
                "path": page.name,
                "sha256": sha256(page.read_bytes()).hexdigest(),
                "signals": {
                    "bodyCharacters": 100,
                    "inlineShapes": 0,
                    "tables": 0,
                    "endsHeading": False,
                    "endsTable": False,
                    "continuesTable": False,
                    "startsSource": False,
                },
            }
        ],
    }
    manifest = tmp_path / "manifest.json"
    manifest.write_text(json.dumps([record]), encoding="utf-8")
    return manifest


def test_distribution_does_not_include_any_review_artifacts(tmp_path: Path) -> None:
    manifest = evidence(tmp_path)
    verified = candidates(tmp_path / "job", manifest, sha256(manifest.read_bytes()).hexdigest())
    output = tmp_path / "new"
    publish_local(verified, output)
    assert {file.name for file in output.iterdir()} == {"document.docx", "document.pdf"}
    assert (output / "document.docx").read_bytes() == (tmp_path / "job/document.docx").read_bytes()
    assert (output / "document.pdf").read_bytes() == (tmp_path / "document.pdf").read_bytes()
    with pytest.raises(FileExistsError):
        publish_local(verified, output)


@pytest.mark.parametrize(
    "name",
    ["job/document.docx", "document.pdf", "document-page-001.png", "manifest.json"],
)
def test_stale_or_changed_bytes_are_refused(tmp_path: Path, name: str) -> None:
    manifest = evidence(tmp_path)
    fingerprint = sha256(manifest.read_bytes()).hexdigest()
    path = tmp_path / name
    path.write_bytes(path.read_bytes() + b"!")
    with pytest.raises(EvidenceError):
        candidates(tmp_path / "job", manifest, fingerprint)


@pytest.mark.parametrize(("external", "line"), [(False, "자료"), (True, "[확인 필요: 검토]")])
def test_internal_and_held_jobs_cannot_be_copied(tmp_path: Path, external: bool, line: str) -> None:
    manifest = evidence(tmp_path, external=external, line=line)
    with pytest.raises(EvidenceError, match="외부용"):
        candidates(tmp_path / "job", manifest, sha256(manifest.read_bytes()).hexdigest())


def test_revision_hold_is_not_overruled(tmp_path: Path) -> None:
    manifest = evidence(tmp_path)
    revision = tmp_path / "revision.json"
    revision.write_text('{"status":"hold","blockers":["수정 규칙 위반"]}', "utf-8")
    with pytest.raises(EvidenceError, match="수정 검토"):
        candidates(tmp_path / "job", manifest, sha256(manifest.read_bytes()).hexdigest(), revision)


def test_result_hash_cannot_be_changed_after_inspection(tmp_path: Path) -> None:
    manifest = evidence(tmp_path)
    path = tmp_path / "job/result.json"
    path.write_bytes(path.read_bytes() + b" ")
    with pytest.raises(EvidenceError, match="검사 기록"):
        candidates(tmp_path / "job", manifest, sha256(manifest.read_bytes()).hexdigest())
