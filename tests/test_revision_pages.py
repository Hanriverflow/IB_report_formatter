"""Page coverage, hash binding and page-level QA findings without requiring Office."""

import base64
import json
from hashlib import sha256
from pathlib import Path

import pytest

from revision_history import History
from revision_pages import page_review
from revision_review import Material, Request, review
from revision_sources import EvidenceError
from scripts.agent_render import render_document

PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a0xsAAAAASUVORK5CYII="
)
DIGEST = sha256(b"fictional package").hexdigest()


def manifest(tmp_path: Path, *, legacy: bool = False) -> Path:
    pages = []
    for i in (1, 2, 3, 4):
        name = f"doc-page-{i:03d}.png"
        (tmp_path / name).write_bytes(PNG)
        signals = {
            "bodyCharacters": 0 if i == 2 else 100,
            "inlineShapes": 0,
            "tables": int(i == 3),
            "endsHeading": i == 1,
            "endsTable": i == 3,
            "continuesTable": i == 3,
            "startsSource": i == 4,
        }
        pages.append(
            {
                "page": i,
                "path": f"C:/previous-machine/{name}",
                "sha256": sha256(PNG).hexdigest().upper(),
                **({} if legacy else {"signals": signals}),
            }
        )
    report = {
        "sourceSha256": DIGEST,
        "sourceSha256After": DIGEST,
        "sourceUnchanged": True,
        "pages": pages,
        "pageCount": 4,
        "expectedPages": 3,
        "visualReview": "pending",
    }
    path = tmp_path / "manifest.json"
    path.write_text(json.dumps([report]), encoding="utf-8-sig")
    return path


def test_measured_page_findings_are_located(tmp_path: Path) -> None:
    result = page_review(manifest(tmp_path), DIGEST, 2)
    assert result["status"] == "checked"
    assert [(entry["page"], entry["kind"]) for entry in result["findings"]] == [
        (1, "trailing_heading"),
        (2, "blank_body"),
        (3, "table_continuation"),
        (4, "separated_source"),
        (4, "unexpected_count"),
        (4, "page_growth"),
    ]


def test_old_manifest_does_not_claim_page_content_review(tmp_path: Path) -> None:
    result = page_review(manifest(tmp_path, legacy=True), DIGEST)
    assert result["status"] == "count_only"
    assert result["findings"] == [{"page": 4, "kind": "unexpected_count"}]


def test_another_document_cannot_supply_page_evidence(tmp_path: Path) -> None:
    with pytest.raises(EvidenceError, match="일치"):
        page_review(manifest(tmp_path), sha256(b"another").hexdigest())


def test_modified_image_is_not_trusted(tmp_path: Path) -> None:
    path = manifest(tmp_path)
    (tmp_path / "doc-page-003.png").write_bytes(PNG + b"!")
    with pytest.raises(EvidenceError, match="3쪽"):
        page_review(path, DIGEST)


@pytest.mark.parametrize(("split_source", "decision"), [(False, "review_required"), (True, "hold")])
def test_table_continuation_is_advisory_but_detached_source_holds(
    tmp_path: Path, split_source: bool, decision: str
) -> None:
    source = tmp_path / "memo.md"
    source.write_text("---\nprofile: plain\n---\n가상 본문입니다.", encoding="utf-8")
    job = tmp_path / "render"
    result = render_document(str(source), str(job))
    path = manifest(tmp_path)
    data = json.loads(path.read_text("utf-8-sig"))
    entry = data[0]
    entry["sourceSha256"] = entry["sourceSha256After"] = result["output"]["sha256"]
    entry["expectedPages"] = 4
    entry["pages"][0]["signals"]["endsHeading"] = False
    entry["pages"][1]["signals"]["bodyCharacters"] = 120
    entry["pages"][3]["signals"]["startsSource"] = split_source
    path.write_text(json.dumps(data), encoding="utf-8")
    outcome = review(Request(Material(job, source, path)), History(tmp_path, "tables", 1))
    assert outcome["status"] == decision
    assert "3쪽: 표 분할" in outcome["summary"]
