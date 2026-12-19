"""A distribution folder must contain only the exact, reviewed external bytes."""

import json
from collections.abc import Callable
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import pytest

from reviewed_copy import _safe_document, candidates, publish_local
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


# ── Each gate on its own (2026-12-20 review: a mutant removing one of these survived) ──


def _rewrite(manifest: Path, **changes: object) -> str:
    """Change the one QA record and return the fingerprint of the manifest as rewritten."""
    (record,) = json.loads(manifest.read_text("utf-8"))
    record.update(changes)
    manifest.write_text(json.dumps([record]), encoding="utf-8")
    return sha256(manifest.read_bytes()).hexdigest()


def test_a_fingerprint_other_than_the_manifest_reviewed_is_refused(tmp_path: Path) -> None:
    manifest = evidence(tmp_path)
    other = sha256(manifest.read_bytes() + b" ").hexdigest()
    with pytest.raises(EvidenceError, match="manifest"):
        candidates(tmp_path / "job", manifest, other)


def test_a_well_formed_pdf_other_than_the_one_reviewed_is_refused(tmp_path: Path) -> None:
    manifest = evidence(tmp_path)
    fingerprint = sha256(manifest.read_bytes()).hexdigest()
    (tmp_path / "document.pdf").write_bytes(b"%PDF-1.7\n%another export\n%%EOF\n")
    with pytest.raises(EvidenceError, match="PDF"):
        candidates(tmp_path / "job", manifest, fingerprint)


def test_a_document_swapped_before_word_qa_is_refused(tmp_path: Path) -> None:
    """QA of another DOCX placed beside the checked result is not a review of the result."""
    manifest = evidence(tmp_path)
    other = tmp_path / "other.md"
    other.write_text("---\nprofile: ib-memo\n---\n검사받지 않은 다른 가상 자료", "utf-8")
    swapped = render_document(str(other), str(tmp_path / "other-job"), external=True)
    assert swapped["ok"]
    document = tmp_path / "job/document.docx"
    document.write_bytes((tmp_path / "other-job/document.docx").read_bytes())
    digest = swapped["output"]["sha256"]
    fingerprint = _rewrite(manifest, sourceSha256=digest, sourceSha256After=digest)
    with pytest.raises(EvidenceError, match="Word 파일이 바뀌었습니다"):
        candidates(tmp_path / "job", manifest, fingerprint)


def test_a_qa_record_without_an_expected_page_count_is_refused(tmp_path: Path) -> None:
    manifest = evidence(tmp_path)
    fingerprint = _rewrite(manifest, expectedPages=0)
    with pytest.raises(EvidenceError, match="예상 쪽수"):
        candidates(tmp_path / "job", manifest, fingerprint)


def _with_part(blob: bytes, name: str, change: Callable[[bytes], bytes] | bytes) -> bytes:
    """Copy a DOCX with one part rewritten or added."""
    target = BytesIO()
    with ZipFile(BytesIO(blob)) as source, ZipFile(target, "w") as copy:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == name and callable(change):
                data = change(data)
            copy.writestr(item, data)
        if not callable(change):
            copy.writestr(name, change)
    return target.getvalue()


def _body(insert: bytes) -> Callable[[bytes], bytes]:
    return lambda xml: xml.replace(b"<w:sectPr", insert + b"<w:sectPr", 1)


@pytest.mark.parametrize(
    ("name", "change", "message"),
    [
        (
            "word/document.xml",
            _body(b'<w:p><w:ins w:id="900" w:author="a"><w:r><w:t>x</w:t></w:r></w:ins></w:p>'),
            "수정 추적",
        ),
        (
            "word/document.xml",
            _body(
                b'<w:p><w:del w:id="901" w:author="a"><w:r><w:delText>x</w:delText></w:r></w:del></w:p>'
            ),
            "수정 추적",
        ),
        (
            "word/document.xml",
            _body(
                b'<w:sdt><w:sdtPr><w:tag w:val="ibrep.term.amount"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>'
            ),
            "내부 조건 태그",
        ),
        (
            "word/document.xml",
            _body(
                b'<w:p><w:moveFrom w:id="902" w:author="a"><w:r><w:t>x</w:t></w:r></w:moveFrom></w:p>'
            ),
            "수정 추적",
        ),
        (
            "word/document.xml",
            _body(
                b'<w:p><w:moveTo w:id="903" w:author="a"><w:r><w:t>x</w:t></w:r></w:moveTo></w:p>'
            ),
            "수정 추적",
        ),
        (
            "word/document.xml",
            _body(
                b'<w:sdt><w:sdtPr><w:tag w:val="ibrep.checks"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>'
            ),
            "내부 조건 태그",
        ),
        ("word/comments.xml", b"<comments/>", "메모"),
        ("word/vbaProject.bin", b"macro", "매크로"),
        ("word/embeddings/oleObject1.bin", b"object", "포함 개체"),
    ],
)
def test_review_marks_internal_tags_and_embedded_content_are_refused(
    tmp_path: Path, name: str, change: Callable[[bytes], bytes] | bytes, message: str
) -> None:
    evidence(tmp_path)
    clean = (tmp_path / "job/document.docx").read_bytes()
    _safe_document(clean)
    with pytest.raises(EvidenceError, match=message):
        _safe_document(_with_part(clean, name, change))


@pytest.mark.parametrize(
    ("key", "value"),
    [("render_warnings", [5]), ("locked_text", "x"), ("audit", {"terms": [1], "issues": []})],
)
def test_a_malformed_result_fails_as_json(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], key: str, value: object
) -> None:
    """2026-12-20 review: an unvalidated result.json ended in a traceback."""
    from scripts.reviewed_copy import main

    manifest = evidence(tmp_path)
    path = tmp_path / "job/result.json"
    path.write_text(json.dumps(json.loads(path.read_text("utf-8")) | {key: value}), "utf-8")
    reviewed = _rewrite(manifest, resultSha256=sha256(path.read_bytes()).hexdigest())

    code = main(
        [
            str(tmp_path / "job"),
            "--pages",
            str(manifest),
            "--reviewed-manifest",
            reviewed,
            "--output-dir",
            str(tmp_path / "out"),
        ]
    )

    assert code == 1 and json.loads(capsys.readouterr().out)["status"] == "failed"
    assert not (tmp_path / "out").exists()


def test_a_document_with_a_damaged_member_fails_as_json(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    """Final review of 2026-12-20: the copy command's zlib branch had no test."""
    from scripts.reviewed_copy import main

    manifest = evidence(tmp_path)
    path = tmp_path / "job/document.docx"
    raw = bytearray(path.read_bytes())
    with ZipFile(path) as package:
        item = package.getinfo("word/document.xml")
    start = item.header_offset + 30 + len(item.filename.encode()) + 8
    raw[start : start + 64] = bytes(64)
    path.write_bytes(bytes(raw))
    digest = sha256(bytes(raw)).hexdigest()
    result = tmp_path / "job/result.json"
    report = json.loads(result.read_text("utf-8"))
    report["output"]["sha256"] = digest
    result.write_text(json.dumps(report), "utf-8")
    reviewed = _rewrite(
        manifest,
        sourceSha256=digest,
        sourceSha256After=digest,
        resultSha256=sha256(result.read_bytes()).hexdigest(),
    )

    code = main(
        [
            str(tmp_path / "job"),
            "--pages",
            str(manifest),
            "--reviewed-manifest",
            reviewed,
            "--output-dir",
            str(tmp_path / "out"),
        ]
    )

    assert code == 1 and json.loads(capsys.readouterr().out)["status"] == "failed"
    assert not (tmp_path / "out").exists()
