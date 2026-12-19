"""One directory per document and numbered review. Never modify a prior version."""

import re
from dataclasses import dataclass
from datetime import UTC, datetime
from hashlib import sha256
from pathlib import Path
from typing import TypedDict

from content_checks import mask_identifiers
from input_safety import read_input_file
from review_screen import revision_screen, save_screen
from revision_inputs import Edition, child, json_value
from revision_sources import EvidenceError, mapping


class Identity(TypedDict):
    document_id: str
    version: int
    created_at: str
    previous_sha256: str | None
    current_sha256: str
    source_sha256: str | None
    ledger_sha256: str | None
    parent_review_sha256: str | None


@dataclass(frozen=True, slots=True)
class History:
    root: Path
    document_id: str
    version: int

    @property
    def folder(self) -> Path:
        if (
            not re.fullmatch(r"[a-z][a-z0-9_-]{0,63}", self.document_id)
            or re.fullmatch(r"con|prn|aux|nul|com[1-9]|lpt[1-9]", self.document_id)
            or mask_identifiers(self.document_id) != self.document_id
            or not 1 <= self.version <= 999999
        ):
            raise EvidenceError("문서 ID 또는 이력 번호가 잘못되었습니다.")
        return child(child(self.root.resolve(), self.document_id), f"v{self.version:06d}")

    def identity(self, previous: Edition | None, current: Edition) -> Identity:
        """Link to the previous review and require its actual document as the baseline."""
        folder = self.folder
        parent_hash = None
        if self.version > 1:
            parent = child(folder.parent, f"v{self.version - 1:06d}")
            raw = read_input_file(child(parent, "revision.json"))
            record = mapping(mapping(json_value(raw)).get("history"))
            if (
                previous is None
                or record.get("document_id") != self.document_id
                or record.get("version") != self.version - 1
                or record.get("current_sha256") != previous.digest
                or record.get("source_sha256") != previous.source_digest
                or record.get("ledger_sha256") != previous.ledger_digest
            ):
                raise EvidenceError("직전 검토의 문서·원고·근거와 비교 기준이 일치하지 않습니다.")
            parent_hash = sha256(raw).hexdigest()
        return {
            "document_id": self.document_id,
            "version": self.version,
            "created_at": datetime.now(UTC).isoformat(),
            "previous_sha256": previous.digest if previous else None,
            "current_sha256": current.digest,
            "source_sha256": current.source_digest,
            "ledger_sha256": current.ledger_digest,
            "parent_review_sha256": parent_hash,
        }

    def save(self, report: str, summary: str, status: str) -> Path:
        """Write the machine record last; an incomplete folder cannot be a baseline."""
        folder = self.folder
        folder.mkdir(parents=True, exist_ok=False)
        with (folder / "review.txt").open("x", encoding="utf-8") as stream:
            stream.write(summary + "\n")
        save_screen(folder / "review.html", revision_screen(status, summary))
        with (folder / "revision.json").open("x", encoding="utf-8") as stream:
            stream.write(report + "\n")
        return folder
