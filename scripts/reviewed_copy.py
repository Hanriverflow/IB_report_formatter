"""Copy an external DOCX and Word-exported PDF after inspection; never send either."""

import argparse
import json
import sys
import zlib
from collections.abc import Sequence
from pathlib import Path
from zipfile import BadZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from reviewed_copy import candidates, publish_local
from revision_sources import EvidenceError


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, allow_abbrev=False)
    parser.add_argument("source", type=Path, help="외부용 document.docx와 result.json이 있는 폴더")
    parser.add_argument("--pages", required=True, type=Path)
    parser.add_argument("--reviewed-manifest", required=True, help="전 쪽 대조한 manifest SHA-256")
    parser.add_argument("--revision", type=Path, help="이 문서에 대한 수정 검토 revision.json")
    parser.add_argument("--output-dir", required=True, type=Path)
    args = parser.parse_args(argv)
    try:
        files = candidates(args.source, args.pages, args.reviewed_manifest, args.revision)
        publish_local(files, args.output_dir)
    except (
        OSError,
        ValueError,
        KeyError,
        TypeError,
        BadZipFile,
        AttributeError,
        zlib.error,
    ) as exc:
        # A damaged member or an unexpected shape is a failed input, never a traceback.
        reason = (
            str(exc) if isinstance(exc, EvidenceError) else "검토 파일과 새 저장 경로를 확인하세요."
        )
        print(json.dumps({"ok": False, "status": "failed", "message": reason}))
        return 1
    print(json.dumps({"ok": True, "status": "copied_locally", "pages": files.pages}))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
