"""Create a local copy of reviewed external artifacts. No rendering or sending here."""

from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from delivery_review import summarise
from docx_audit import _parse_xml_part
from input_safety import read_input_file
from revision_inputs import _document, child, json_value
from revision_pages import page_review
from revision_sources import EvidenceError, mapping


@dataclass(frozen=True, slots=True)
class ReviewedFiles:
    docx: bytes
    pdf: bytes
    pages: int


def _safe_document(blob: bytes) -> None:
    _document(blob)
    with ZipFile(BytesIO(blob)) as archive:
        for member in archive.namelist():
            name = member.lower()
            if name.startswith(("word/comments", "word/embeddings/", "word/vbaproject")):
                raise EvidenceError("메모·포함 개체·매크로가 있는 파일은 배포할 수 없습니다.")
            if not name.endswith(".xml"):
                continue
            xml = _parse_xml_part(archive.read(member))
            if xml is None:
                raise EvidenceError("Word XML을 확인할 수 없습니다.")
            for element in xml.iter():
                if not isinstance(element.tag, str):
                    continue
                if element.tag.rsplit("}", 1)[-1] in {"ins", "del", "moveFrom", "moveTo"}:
                    raise EvidenceError("수정 추적 기록을 확인하세요.")
                for value in element.attrib.values():
                    if value.startswith(("ibrep.term.", "ibrep:term:")) or value == "ibrep.checks":
                        raise EvidenceError("내부 조건 태그나 계산 속성이 남아 있습니다.")


def candidates(
    render: Path,
    manifest: Path,
    reviewed_hash: str,
    revision: Path | None = None,
) -> ReviewedFiles:
    """Use the exact bytes attested by the operator, not a path in a report."""
    report = read_input_file(child(render, "result.json"))
    result = mapping(json_value(report))
    if (
        result.get("ok") is not True
        or result.get("external") is not True
        or result.get("status") != "ready_for_review"
        or result.get("draft") is not False
        or result.get("diagnostics") != []
        or result.get("content_check_errors") != []
        or result.get("unresolved_markers") != []
        or result.get("identifier_shapes") != []
        or result.get("local_links") != 0
        or result.get("table_totals") != []
        or mapping(result.get("delivery_readiness")).get("blockers") != {}
        or mapping(result.get("expected_terms")).get("status") not in ("matched", "not_requested")
        or mapping(result.get("delivery_readiness")).get("status") != "review_required"
        or mapping(result.get("audit")).get("issues") != []
        or summarise(result)["status"] != "review_required"
    ):
        raise EvidenceError("정상 검토된 외부용 사본만 배포할 수 있습니다.")
    docx = read_input_file(child(render, "document.docx"))
    digest = sha256(docx).hexdigest()
    if mapping(result.get("output")).get("sha256") != digest:
        raise EvidenceError("검토 이후 Word 파일이 바뀌었습니다.")
    _safe_document(docx)
    raw = read_input_file(manifest)
    if sha256(raw).hexdigest() != reviewed_hash.lower():
        raise EvidenceError("검토한 manifest SHA-256과 일치하지 않습니다.")
    pages = page_review(manifest, digest)
    if (
        pages["manifest_sha256"] != reviewed_hash.lower()
        or pages["status"] != "checked"
        or not pages["pages"]
        or pages["pages"] != pages["expected"]
        or any(
            finding["kind"] not in {"sparse_body", "table_continuation"}
            for finding in pages["findings"]
        )
    ):
        raise EvidenceError("Word 페이지 점검 또는 예상 쪽수 확인이 필요합니다.")
    if revision:
        record = mapping(json_value(read_input_file(revision)))
        if (
            record.get("status") != "review_required"
            or record.get("blockers") != []
            or mapping(record.get("history")).get("current_sha256") != digest
            or mapping(record.get("pages")).get("manifest_sha256") != reviewed_hash.lower()
        ):
            raise EvidenceError("수정 검토가 보류 상태이거나 이 문서의 검토 기록이 아닙니다.")
    records = json_value(raw)
    if not isinstance(records, list):
        raise EvidenceError("Word QA 기록이 잘못되었습니다.")
    entry = next(
        r for r in records if isinstance(r, dict) and str(r.get("sourceSha256")).lower() == digest
    )
    if sha256(report).hexdigest() != str(entry.get("resultSha256")).lower():
        raise EvidenceError("작성 검사 기록이 QA 당시와 다릅니다. 외부본 폴더에서 다시 확인하세요.")
    pdf = read_input_file(child(manifest.parent, "document.pdf"))
    if (
        not pdf.startswith(b"%PDF-")
        or not pdf.rstrip().endswith(b"%%EOF")
        or sha256(pdf).hexdigest() != str(entry.get("pdfSha256")).lower()
    ):
        raise EvidenceError("검토한 PDF와 일치하지 않습니다.")
    return ReviewedFiles(docx, pdf, pages["pages"])


def publish_local(files: ReviewedFiles, destination: Path) -> None:
    """Stage only the two checked byte streams. Refuse a pre-existing destination."""
    if destination.exists() or destination.is_symlink():
        raise FileExistsError("배포 폴더는 새 이름을 사용하세요.")
    destination.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=destination.parent, prefix=".ib-release-") as folder:
        staged = Path(folder) / "reviewed"
        staged.mkdir()
        for ext, data in (("docx", files.docx), ("pdf", files.pdf)):
            with (staged / f"document.{ext}").open("xb") as stream:
                stream.write(data)
        staged.rename(destination)
