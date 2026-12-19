"""Bind review inputs to actual files. Never follow paths from result or manifest JSON."""

import json
from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from docx import Document
from docx.document import Document as DocxDocument

from data_spec import Json, _unique
from document_model import DocumentModel
from docx_audit import audit_file
from input_safety import read_input_file, validate_xml_strings
from md_parser import parse_markdown_file
from revision_sources import EvidenceError, Ledger, ledger, mapping


def json_value(data: bytes) -> Json:
    try:
        value: Json = json.loads(data.decode("utf-8-sig"), object_pairs_hook=_unique)
    except (RecursionError, UnicodeError, json.JSONDecodeError) as exc:
        raise EvidenceError("검토 자료가 올바른 UTF-8 JSON이 아닙니다.") from exc
    validate_xml_strings(value)
    return value


def child(root: Path, name: str) -> Path:
    path = root / name
    if path.resolve().parent != root.resolve() or path.is_symlink():
        raise EvidenceError("검토 폴더 밖의 파일은 읽을 수 없습니다.")
    return path


def _document(data: bytes) -> DocxDocument:
    """Audit an immutable private copy, then open exactly the audited bytes."""
    with ZipFile(BytesIO(data)) as archive:
        entries = archive.infolist()
        if (
            len(entries) > 4096
            or len({e.filename.casefold() for e in entries}) != len(entries)
            or sum(e.file_size for e in entries) > 128 * 1024**2
        ):
            raise EvidenceError("Word 패키지에 중복 항목이 있거나 크기 제한을 초과했습니다.")
    with TemporaryDirectory(prefix="ib-review-") as folder:
        snapshot = Path(folder) / "snapshot.docx"
        with snapshot.open("xb") as stream:
            stream.write(data)
        if audit_file(str(snapshot)).issues:
            raise EvidenceError("Word 구조 검사에 실패한 파일은 비교할 수 없습니다.")
    return Document(BytesIO(data))


@dataclass(frozen=True, slots=True)
class Edition:
    document: DocxDocument
    digest: str
    model: DocumentModel | None = None
    source_digest: str | None = None
    evidence: Ledger | None = None
    ledger_digest: str | None = None
    readiness: str = "unavailable"


def edition(path: Path, source: Path | None = None) -> Edition:
    """Accept a render directory, a data job or a DOCX without original sources."""
    root = path.resolve()
    if root.is_file():
        if source is not None or root.suffix.lower() != ".docx":
            raise EvidenceError("원고를 대조하려면 Word 파일 대신 작성 결과 폴더를 지정하세요.")
        data = read_input_file(root)
        return Edition(_document(data), sha256(data).hexdigest())
    is_job = not child(root, "result.json").exists()
    folder = child(root, "render") if is_job else root
    result = mapping(json_value(read_input_file(child(folder, "result.json"))))
    if result.get("ok") is not True:
        raise EvidenceError("정상 생성된 문서만 검토할 수 있습니다.")
    expected = mapping(result.get("output")).get("sha256")
    paths = [p for p in folder.glob("document*.docx") if child(folder, p.name).is_file()]
    if len(paths) != 1:
        raise EvidenceError("결과 폴더에 검토할 Word 문서가 하나만 있어야 합니다.")
    data = read_input_file(child(folder, paths[0].name))
    digest = sha256(data).hexdigest()
    if digest != expected:
        raise EvidenceError("Word 파일과 작성 결과의 해시가 다릅니다.")
    status = mapping(result.get("delivery_readiness")).get("status")
    if status not in ("review_required", "hold"):
        raise EvidenceError("제출 준비 상태가 없습니다.")
    document = _document(data)
    if is_job and source is None:
        source = child(root, "draft.md")
    if source is None:
        return Edition(document, digest, readiness=str(status))
    raw = read_input_file(source)
    source_hash = sha256(raw).hexdigest()
    if source_hash != mapping(result.get("input")).get("sha256"):
        raise EvidenceError("원고와 작성 결과의 해시가 다릅니다.")
    profile = result.get("profile")
    if not isinstance(profile, str):
        raise EvidenceError("문서 프로필을 확인할 수 없습니다.")
    model = parse_markdown_file(BytesIO(raw), profile=profile)
    evidence = None
    ledger_hash = None
    if is_job:
        blob = read_input_file(child(root, "source-ledger.json"))
        evidence = ledger(mapping(json_value(blob)), model, source_hash)
        ledger_hash = sha256(blob).hexdigest()
    return Edition(document, digest, model, source_hash, evidence, ledger_hash, str(status))
