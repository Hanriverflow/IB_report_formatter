"""Export generated DOCX files to PDF with Microsoft Word on macOS.

The macOS counterpart of ``word_visual_qa.ps1``. Word opens each document as a
recipient would and saves a PDF. The script updates no field itself, but Word
for Mac refreshes the table of contents when it exports, so the manifest
records two page counts: ``pageCount`` is the PDF's, ``pageCountInWord`` is
what Word reported before the export. It also records hashes, the Word version
and ``visualReview: pending``: a person or an agent still has to look at every
page. Documents exported before a failure keep their manifest entries.

Usage:
    uv run python scripts/word_visual_qa_mac.py INPUT_DIR OUTPUT_DIR [--expected-pages N]

OUTPUT_DIR must be new or empty. The first run asks macOS for permission to
control Word; the operator answers that prompt.
"""

import argparse
import hashlib
import json
import shutil
import subprocess
import sys
import time
import uuid
from pathlib import Path
from typing import Any

# Word for Mac is sandboxed: it opens and saves without a file-access prompt
# only inside its own group container.
OFFICE_CONTAINER = Path.home() / "Library" / "Group Containers" / "UBF8T346G9.Office"
SCRIPT_TIMEOUT = 120
OPEN_TIMEOUT = 60

# Word ignores a file handed to it by `open -g` while it runs in the background.
_OPEN = """
on run argv
    tell application "Microsoft Word" to open file name (item 1 of argv)
end run
"""

_EXPORT = """
on run argv
    set docName to item 1 of argv
    set outPath to item 2 of argv
    tell application "Microsoft Word"
        set theDoc to document docName
        set pageCount to compute statistics theDoc statistic statistic pages
        save as theDoc file name outPath file format format PDF
        close theDoc saving no
        return pageCount
    end tell
end run
"""

_CLOSE = """
on run argv
    tell application "Microsoft Word"
        if (name of every document) contains (item 1 of argv) then
            close document (item 1 of argv) saving no
        end if
    end tell
end run
"""

_PDF_PAGES = """
use framework "Quartz"
on run argv
    set theURL to current application's NSURL's fileURLWithPath:(item 1 of argv)
    set thePDF to current application's PDFDocument's alloc()'s initWithURL:theURL
    if thePDF is missing value then error "not a PDF"
    return (thePDF's pageCount()) as integer
end run
"""


class WordError(RuntimeError):
    """Word did not do what the script asked."""


def _osascript(script: str, *arguments: str) -> str:
    try:
        done = subprocess.run(
            ["osascript", "-e", script, *arguments],
            capture_output=True,
            text=True,
            timeout=SCRIPT_TIMEOUT,
            check=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise WordError("Word did not answer; it may be showing a dialog.") from exc
    if done.returncode != 0:
        raise WordError(done.stderr.strip() or "Word returned an error.")
    return done.stdout.strip()


def _open_documents() -> list[str]:
    names = _osascript(
        'tell application "Microsoft Word"\n'
        'if (count of documents) is 0 then return ""\n'
        "set AppleScript's text item delimiters to linefeed\n"
        "return (name of every document) as text\n"
        "end tell"
    )
    return [name for name in names.splitlines() if name]


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def _count(answer: str, what: str) -> int:
    try:
        return int(answer)
    except ValueError as exc:
        raise WordError(f"No page count for {what}: {answer!r}") from exc


def export_pdf(source: Path, target: Path, workspace: Path) -> tuple[int, int]:
    """Have Word open a copy of ``source`` and save it as ``target``.

    Args:
        source: The DOCX to check; it is never opened itself.
        target: Where the PDF goes.
        workspace: A folder inside Word's container for the copies.

    Returns:
        The page count Word reported before the export, and the PDF's.
    """
    copy = workspace / f"{uuid.uuid4().hex}.docx"
    exported = copy.with_suffix(".pdf")
    shutil.copyfile(source, copy)
    try:
        _osascript(_OPEN, str(copy))
        deadline = time.monotonic() + OPEN_TIMEOUT
        while copy.name not in _open_documents():
            if time.monotonic() > deadline:
                raise WordError(f"Word did not open {source.name}; it may be showing a dialog.")
            time.sleep(1)
        in_word = _count(_osascript(_EXPORT, copy.name, str(exported)), source.name)
    except WordError:
        # The workspace is removed afterwards; Word must not keep a copy from it open.
        try:
            _osascript(_CLOSE, copy.name)
        except WordError:
            pass
        raise
    if not exported.is_file():
        raise WordError(f"Word saved no PDF for {source.name}.")
    shutil.move(exported, target)
    return in_word, _count(_osascript(_PDF_PAGES, str(target)), target.name)


def run(input_dir: Path, output_dir: Path, expected_pages: int) -> list[dict[str, Any]]:
    """Export every DOCX of ``input_dir`` and write ``manifest.json``.

    Args:
        input_dir: Folder holding the DOCX files.
        output_dir: New or empty folder for the PDFs and the manifest.
        expected_pages: Page count every document must have, or 0 for none.

    Returns:
        The manifest entries, one per document.

    Raises:
        WordError: Word failed; the manifest holds the documents exported before.
    """
    if not input_dir.is_dir():
        raise WordError("No DOCX files found.")
    files = sorted(
        p
        for p in input_dir.iterdir()
        if p.suffix.lower() == ".docx" and p.is_file() and not p.name.startswith("~$")
    )
    if not files:
        raise WordError("No DOCX files found.")
    if output_dir.exists() and (not output_dir.is_dir() or any(output_dir.iterdir())):
        raise WordError("The output directory must be new or empty.")
    if not OFFICE_CONTAINER.is_dir():
        raise WordError("Microsoft Word for Mac is not set up for this user.")
    output_dir.mkdir(parents=True, exist_ok=True)
    version = _osascript('tell application "Microsoft Word" to return version')
    workspace = OFFICE_CONTAINER / f"ibrep-qa-{uuid.uuid4().hex}"
    workspace.mkdir()
    entries: list[dict[str, Any]] = []
    try:
        for source in files:
            before = _sha256(source)
            target = output_dir / f"{source.stem}.pdf"
            in_word, pages = export_pdf(source, target, workspace)
            entries.append(
                {
                    "source": source.name,
                    "sourceSha256": before,
                    "sourceUnchanged": _sha256(source) == before,
                    "pdf": target.name,
                    "pdfSha256": _sha256(target),
                    "wordVersion": version,
                    "platform": "macOS",
                    "fieldsUpdatedBeforeExport": False,
                    "pageCountInWord": in_word,
                    "pageCount": pages,
                    "expectedPages": expected_pages,
                    "pageCountMatches": expected_pages in (0, pages),
                    "visualReview": "pending",
                }
            )
    finally:
        shutil.rmtree(workspace, ignore_errors=True)
        manifest = output_dir / "manifest.json"
        manifest.write_text(
            json.dumps(entries, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
    return entries


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("input_dir", type=Path)
    parser.add_argument("output_dir", type=Path)
    parser.add_argument("--expected-pages", type=int, default=0)
    arguments = parser.parse_args(argv)
    if sys.platform != "darwin":
        parser.error("This script needs macOS; on Windows use word_visual_qa.ps1.")
    if arguments.expected_pages < 0:
        parser.error("--expected-pages must be zero (unspecified) or positive.")
    try:
        entries = run(arguments.input_dir, arguments.output_dir, arguments.expected_pages)
    except (WordError, OSError, subprocess.CalledProcessError) as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1
    for entry in entries:
        print(f"{entry['source']}: {entry['pageCount']} page(s)")
    for entry in entries:
        if not entry["sourceUnchanged"]:
            print(f"[ERROR] {entry['source']} changed during the check.", file=sys.stderr)
    passed = all(entry["pageCountMatches"] and entry["sourceUnchanged"] for entry in entries)
    return 0 if passed else 1


if __name__ == "__main__":
    raise SystemExit(main())
