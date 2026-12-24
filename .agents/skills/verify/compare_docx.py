"""List the XML differences between two DOCX files, part by part.

Usage:
    uv run python .agents/skills/verify/compare_docx.py OLD.docx NEW.docx [--full]

By default each changed part is summed up: every tag or text that one file has
more often than the other, with how many times. `--full` prints the differences
in place. Save times are left out and pictures are compared by content only.
Exits with 0 when the files are the same, 1 when they differ and 2 when one
cannot be read.
"""

import argparse
import difflib
import re
import sys
import zipfile
from collections import Counter
from pathlib import Path

_SAVE_TIME = re.compile(rb"(<dcterms:(?:created|modified)[^>]*>)[^<]*")


def read_parts(path: Path) -> dict[str, bytes]:
    """Read every part of a DOCX, with its save times blanked.

    Args:
        path: The DOCX to read.

    Returns:
        Each part's content by its name in the package.
    """
    with zipfile.ZipFile(path) as package:
        return {name: _SAVE_TIME.sub(rb"\1", package.read(name)) for name in package.namelist()}


def as_lines(part: bytes) -> list[str]:
    """Put each tag and each text of an XML part on its own line."""
    return re.sub(r">(?!\n)|(?<!\n)(?=</)", lambda m: m[0] + "\n", part.decode("utf-8")).split("\n")


def summary(before: list[str], after: list[str]) -> list[str]:
    """Count the lines that one version has more often than the other."""
    counts = (("-", Counter(before) - Counter(after)), ("+", Counter(after) - Counter(before)))
    lines = [
        f"{sign} {count:>4} x {line}"
        for sign, found in counts
        for line, count in found.most_common()
    ]
    return lines or ["  same tags and text in another order; see --full"]


def main() -> int:
    """Print the differences and return the exit code."""
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("old", type=Path)
    parser.add_argument("new", type=Path)
    parser.add_argument("--full", action="store_true", help="print the differences in place")
    arguments = parser.parse_args()
    try:
        old, new = read_parts(arguments.old), read_parts(arguments.new)
    except (OSError, zipfile.BadZipFile) as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2
    changed = [name for name in sorted(old | new) if old.get(name) != new.get(name)]
    for name in changed:
        if name not in old or name not in new:
            print(f"== {name}: only in {'new' if name in new else 'old'}")
        elif not name.endswith((".xml", ".rels")):
            print(f"== {name}: content differs")
        else:
            print(f"== {name}")
            before, after = as_lines(old[name]), as_lines(new[name])
            if arguments.full:
                lines = list(difflib.unified_diff(before, after, lineterm="", n=2))[2:]
            else:
                lines = summary(before, after)
            print("\n".join(lines))
    print(f"{len(changed)} part(s) differ")
    return 1 if changed else 0


if __name__ == "__main__":
    raise SystemExit(main())
