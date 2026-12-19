"""Review an IB render or data job against an earlier version without editing either."""

import argparse
import json
import sys
import zlib
from collections.abc import Sequence
from pathlib import Path
from zipfile import BadZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from revision_history import History
from revision_review import Material, Request, review
from revision_sources import EvidenceError


def main(argv: Sequence[str] | None = None) -> int:
    """Write internal evidence only to a new numbered directory."""
    parser = argparse.ArgumentParser(description=__doc__, allow_abbrev=False)
    parser.add_argument("source", type=Path, help="작성 결과 폴더 또는 DOCX")
    parser.add_argument("--output-dir", type=Path, required=True, help="내부 검토 이력 상위 폴더")
    parser.add_argument("--document-id", required=True, help="문서별 고유 영문 소문자 ID")
    parser.add_argument("--version", required=True, type=int, help="1부터 시작하는 검토 순번")
    parser.add_argument("--draft", type=Path)
    parser.add_argument("--previous", type=Path)
    parser.add_argument("--previous-draft", type=Path)
    parser.add_argument("--policy", type=Path)
    parser.add_argument("--pages", type=Path)
    parser.add_argument("--previous-pages", type=Path)
    args = parser.parse_args(argv)
    try:
        if not args.previous and (args.previous_draft or args.previous_pages):
            raise EvidenceError("이전 원고·페이지를 지정할 때는 --previous가 필요합니다.")
        current = Material(args.source, args.draft, args.pages)
        previous = (
            Material(args.previous, args.previous_draft, args.previous_pages)
            if args.previous
            else None
        )
        history = History(args.output_dir, args.document_id, args.version)
        result = review(Request(current, previous, args.policy), history)
    except (
        OSError,
        ValueError,
        BadZipFile,
        KeyError,
        RuntimeError,
        TypeError,
        AttributeError,
        zlib.error,
    ) as exc:
        # A damaged member or an unexpected shape is a failed input, never a traceback.
        message = (
            str(exc) if isinstance(exc, EvidenceError) else "입력 형식·경로·이력 중복을 확인하세요."
        )
        print(json.dumps({"ok": False, "status": "failed", "message": message}))
        return 1
    print(json.dumps(result))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
