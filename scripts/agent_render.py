"""Strict, JSON-reporting entry point for a Codex document authoring workflow.

Changelog (Codex workflow):
    - Reuse the converter registry, preserve source-relative assets, and report
      exact term comparisons separately from structural and visual review.

Changelog (render warnings):
    - `render_warnings` lists the renderer's warnings that never reject a
      document (an image without a description, a split negative amount).

Changelog (unresolved markers, hangeul-gosu review H1):
    - `unresolved_markers` lists every `[확인 필요: …]`, `[… 확인]` and `○○`
      a reader sees in the rendered document, with its part, the heading
      before it and its context (`content_checks.unresolved_markers`). It
      never changes `ok` or the document.

Changelog (content checks, hangeul-gosu review H3, H4):
    - `office_notation` lists an office letter's dates, times, amounts and
      attachment lines that differ from the 편람 notation (empty for other
      profiles); `abbreviation_reuse` lists a long name written again after
      `(이하 “X”)` defined a short one. Neither changes `ok` or the document.
    - A content check that raises is listed in `content_check_errors` (the
      check, the error type and message); the other checks still run.

Changelog (totals rows, hangeul-gosu review HD2):
    - `table_totals` lists each row a table spec names in `total_rows` whose
      amounts differ from the sum of the rows above it, cannot be added or
      cannot be a sum; `table_totals_checked` counts the total cells that
      were compared. Neither changes `ok` or the document.

Changelog (changes between renders and locked wording, hangeul-gosu review H6):
    - `--previous-docx` fills `text_changes`: where the shown text of the new
      document differs from an earlier DOCX. `--locked-text` fills
      `locked_text`: the paragraphs of a UTF-8 text file the new document
      does not show, whitespace aside. Each entry has a `status`
      (`not_requested`, `compared` or `checked`, `failed`); neither changes
      `ok` or the document.

Changelog (declared term groups and required items, hangeul-gosu review H12, H13):
    - `--document-checks` takes a JSON object. Its `term_groups` fill
      `term_variants` (a group of expressions for one thing, shown in two or
      more forms) and its `required` fill `required_items` (expressions the
      document does not show). Only what the file declares is read; neither
      changes `ok` or the document.

Changelog (prose points, hangeul-gosu review H5):
    - `prose_style` lists genre-neutral wording points (`prose_checks`): a
      double passive, `~에 있어서`, `~을 필요로 하다`, a dash or exclamation
      mark in a sentence, an emoji, `단순한 A가 아니라 B`, and a table that
      mixes sentence endings. Code, quoted text, locked wording and house
      wording are not read. Advice only: it never changes `ok`.

Changelog (fonts, hangeul-gosu review H15):
    - `fonts_used` lists the fonts the rendered document names, with the
      runs and the style or numbering definitions that name each.

Changelog (identifier shapes, hangeul-gosu review H11, owner decision HD7):
    - `identifier_shapes` lists the resident and foreigner registration
      numbers the rendered document shows, masked, with their place. It
      never changes `ok` or the document.
    - Every list that quotes the document has those numbers masked before the
      result is written and returned (2026-12-10).
"""

import argparse
import hashlib
import json
import sys
from collections.abc import Iterable, Sequence
from contextlib import redirect_stdout
from pathlib import Path
from typing import Any, Never

# This source-checkout tool must also work when invoked from another directory.
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))


def _coded_diagnostics(issues: Iterable[str]) -> list[dict[str, str]]:
    """Keep each coded issue intact, including punctuation inside file paths."""
    from input_safety import RejectionCode

    return [
        {"code": code.value, "message": issue}
        for issue in issues
        for code in RejectionCode
        if issue.startswith(f"[{code}] ")
    ]


def _rejection_diagnostics(error: BaseException) -> list[dict[str, str]]:
    """Collect individual issues from documented rejections in a cause chain."""
    from input_safety import InputLimitError, StrictValidationError

    diagnostics = []
    current: BaseException | None = error
    visited: set[int] = set()
    while current is not None and id(current) not in visited:
        visited.add(id(current))
        if isinstance(current, StrictValidationError):
            diagnostics.extend(_coded_diagnostics(current.issues))
        elif isinstance(current, InputLimitError):
            diagnostics.extend(_coded_diagnostics((str(current),)))
        current = current.__cause__
    return diagnostics


def _sha256(path: Path, *, markdown: bool = False) -> str:
    if markdown:
        from input_safety import read_input_file

        return hashlib.sha256(read_input_file(path)).hexdigest()
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def _reject_duplicate_keys(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    values: dict[str, Any] = {}
    for key, value in pairs:
        if key in values:
            raise ValueError(f"Duplicate expected-term key: {key}")
        values[key] = value
    return values


def render_document(
    source: str,
    output_dir: str,
    profile: str | None = None,
    expected_terms: str | None = None,
    previous_docx: str | None = None,
    locked_text: str | None = None,
    document_checks: str | None = None,
) -> dict[str, Any]:
    """Render one source in an exclusively reserved output directory.

    Args:
        source: Original Markdown path, retained for relative asset resolution.
        output_dir: A directory that must not already exist.
        profile: Explicit parser and renderer profile override, if requested.
        expected_terms: Optional JSON object of exact string term values.
        previous_docx: Optional earlier DOCX; the result lists where the shown
            text of the new document differs from it (``text_changes``).
        locked_text: Optional UTF-8 text of paragraphs that must be shown as
            written, one a line; the result lists those the new document does
            not show (``locked_text``).
        document_checks: Optional JSON object declaring ``term_groups`` (a
            group's name to the expressions that are one thing) and
            ``required`` (expressions the document must show); the result
            lists the groups shown in several forms (``term_variants``) and
            the items not shown (``required_items``).

    Returns:
        JSON-compatible evidence; ``ok`` covers strict rendering and structural
        issues only, not factual completeness, financial validity or page layout.
        ``render_warnings``, ``unresolved_markers``, ``office_notation``,
        ``abbreviation_reuse``, ``table_totals``, ``table_totals_checked``,
        ``text_changes``, ``locked_text``, ``term_variants``, ``required_items``,
        ``prose_style``, ``fonts_used``, ``identifier_shapes`` and
        ``content_check_errors`` never change ``ok``.
        Audit failures retain generated files for diagnosis; input, term and
        strict-render failures produce no DOCX.
    """
    result: dict[str, Any] = {
        "ok": False,
        "status": "failed",
        "stage": "setup",
        "diagnostics": [],
        "input": {"path": str(source), "sha256": None},
        "output": {"directory": str(output_dir), "path": None, "sha256": None},
        "profile": profile,
        "audit": None,
        "render_warnings": [],
        "unresolved_markers": [],
        "office_notation": [],
        "abbreviation_reuse": [],
        "table_totals": [],
        "table_totals_checked": 0,
        "text_changes": {"status": "not_requested", "changes": []},
        "locked_text": {"status": "not_requested", "checked": 0, "findings": []},
        "term_variants": {"status": "not_requested", "checked": 0, "findings": []},
        "required_items": {"status": "not_requested", "checked": 0, "findings": []},
        "prose_style": [],
        "fonts_used": [],
        "identifier_shapes": [],
        "content_check_errors": [],
        "visual_review": "not_performed",
        "expected_terms": {
            "status": "not_requested",
            "checked": 0,
            "scope": "Exact comparison with parsed terms only; not source truth or prose completeness.",
        },
    }
    house_texts: list[str] = []
    owned_directory: Path | None = None
    rejection_types: tuple[type[ValueError], ...] = ()
    try:
        source_path = Path(source).resolve()
        destination = Path(output_dir).resolve()
        result["input"]["path"] = str(source_path)
        result["output"]["directory"] = str(destination)
        expected_path = Path(expected_terms).resolve() if expected_terms is not None else None
        previous_path = Path(previous_docx).resolve() if previous_docx is not None else None
        locked_path = Path(locked_text).resolve() if locked_text is not None else None
        checks_path = Path(document_checks).resolve() if document_checks is not None else None
        for input_path in (source_path, expected_path, previous_path, locked_path, checks_path):
            if input_path is not None and input_path.is_relative_to(destination):
                raise ValueError("Output directory must not contain an input file")
        # mkdir is the reservation: no pre-check race and no reuse of even empty directories.
        destination.mkdir(parents=True, exist_ok=False)
        owned_directory = destination
        result["stage"] = "input"
        with redirect_stdout(sys.stderr):
            from input_safety import ConversionRejection

            rejection_types = (ConversionRejection,)
            result["input"]["sha256"] = _sha256(source_path, markdown=True)
            from converters import get_default_registry

            registry = get_default_registry()
            result["stage"] = "parse"
            model = registry.convert(source_path, profile=profile)
            result["profile"] = model.parsed_profile
            if model.warnings:
                result["diagnostics"].extend(
                    {"code": "input_validation", "message": message} for message in model.warnings
                )
                result["diagnostics"].extend(_coded_diagnostics(model.warnings))
                raise ValueError("Strict input validation failed")
            if expected_path is not None:
                result["stage"] = "expected_terms"
                comparison = result["expected_terms"]
                comparison.update({"path": str(expected_path), "status": "invalid"})
                comparison["sha256"] = _sha256(expected_path)
                expected = json.loads(
                    expected_path.read_text(encoding="utf-8-sig"),
                    object_pairs_hook=_reject_duplicate_keys,
                )
                if not isinstance(expected, dict) or any(
                    not isinstance(key, str) or not isinstance(value, str)
                    for key, value in expected.items()
                ):
                    raise ValueError(
                        "Expected terms must be a JSON object of string keys and values"
                    )
                actual = model.metadata.extra.get("terms", {})
                mismatches = [key for key, value in expected.items() if actual.get(key) != value]
                comparison.update(
                    {
                        "checked": len(expected),
                        "status": "mismatch"
                        if mismatches
                        else ("matched" if expected else "empty"),
                        "mismatched_keys": mismatches,
                    }
                )
                if mismatches:
                    raise ValueError("Expected terms absent or different: " + ", ".join(mismatches))
            result["stage"] = "render"
            saved = Path(
                registry.convert(
                    model,
                    output_format="docx",
                    output_path=destination / "document.docx",
                    strict=True,
                    profile=profile,
                    render_warnings=result["render_warnings"],
                    house_texts=house_texts,
                )
            ).resolve()
            result["output"].update({"path": str(saved), "sha256": _sha256(saved)})
            result["stage"] = "audit"
            from docx import Document

            from docx_audit import audit_to_dict, inspect_document, inspect_terms

            document = Document(str(saved))
            audit = inspect_document(document)
            result["audit"] = audit_to_dict(audit, inspect_terms(document))
            _run_content_checks(document, result)
            _run_table_totals(model, result)
            _run_revision_checks(document, result, previous_path, locked_path)
            _run_declared_checks(document, result, checks_path)
            _run_prose_style(document, result, locked_path, house_texts)
            if audit.issues:
                result["diagnostics"].extend(
                    {"code": "structural_issue", "message": message} for message in audit.issues
                )
                raise ValueError("Structural audit failed; generated DOCX retained for diagnosis")
        result.update({"ok": True, "status": "ready_for_review", "stage": "complete"})
    except Exception as exc:
        # Dedicated rejection subclasses retain the runner's earlier ValueError entry.
        code = "ValueError" if isinstance(exc, rejection_types) else type(exc).__name__
        result["diagnostics"].append({"code": code, "message": str(exc)})
        if rejection_types:
            result["diagnostics"].extend(_rejection_diagnostics(exc))
    _mask_quoted_identifiers(result)
    if owned_directory is not None:
        try:
            with (owned_directory / "result.json").open("x", encoding="utf-8") as stream:
                json.dump(result, stream, ensure_ascii=False, indent=2)
                stream.write("\n")
        except Exception as exc:
            result.update({"ok": False, "status": "failed", "stage": "report"})
            result["diagnostics"].append({"code": type(exc).__name__, "message": str(exc)})
    return result


def _run_content_checks(document: Any, result: dict[str, Any]) -> None:
    """Fill the content-check lists of the result.

    Content checks never change ``ok`` (owner decision HD3), so a check that
    raises is recorded under ``content_check_errors`` and the others still run.

    Args:
        document: The saved DOCX, open for reading.
        result: The runner's result, whose ``profile`` is already set.
    """
    import content_checks

    names = ["unresolved_markers"]
    if result["profile"] == "office-letter":
        names.append("office_notation")
    names.extend(["abbreviation_reuse", "fonts_used", "identifier_shapes"])
    for name in names:
        try:
            result[name] = getattr(content_checks, name)(document)
        except Exception as exc:  # an advisory list never decides `ok`
            result["content_check_errors"].append(
                {"check": name, "code": type(exc).__name__, "message": str(exc)}
            )


# Lists that quote the document's text, and for an entry the key that holds its list.
_QUOTING_LISTS: dict[str, str | None] = {
    "unresolved_markers": None,
    "office_notation": None,
    "abbreviation_reuse": None,
    "table_totals": None,
    "prose_style": None,
    "text_changes": "changes",
    "locked_text": "findings",
    "term_variants": "findings",
    "required_items": "findings",
}


def _mask_quoted_identifiers(result: dict[str, Any]) -> None:
    """Mask registration numbers in every list of the result that quotes the document.

    `identifier_shapes` reports a number masked; without this the same number
    stood in full in a marker's context or a changed paragraph. Paths, hashes,
    diagnostics and render warnings are left as they are: they name files and
    settings, not the document's text. A failure is recorded like a failing
    check and leaves the lists as they were.

    Args:
        result: The runner's result, about to be written and returned.
    """
    try:
        import content_checks

        for name, key in _QUOTING_LISTS.items():
            if key is None:
                result[name] = content_checks.mask_identifiers(result[name])
            else:
                result[name][key] = content_checks.mask_identifiers(result[name][key])
    except Exception as exc:  # reporting goes on; `ok` is not decided here
        result["content_check_errors"].append(
            {"check": "identifier_masking", "code": type(exc).__name__, "message": str(exc)}
        )


def _run_table_totals(model: Any, result: dict[str, Any]) -> None:
    """Fill ``table_totals`` and ``table_totals_checked`` from the parsed model.

    The totals rows are read from the model the document was rendered from:
    the DOCX does not say which rows a table spec listed. Like the content
    checks, the list never changes ``ok`` (owner decision HD2), so an error is
    recorded under ``content_check_errors``.

    Args:
        model: The parsed model that was rendered.
        result: The runner's result.
    """
    from document_profiles import table_totals

    try:
        result["table_totals"], result["table_totals_checked"] = table_totals(model)
    except Exception as exc:  # an advisory list never decides `ok`
        result["content_check_errors"].append(
            {"check": "table_totals", "code": type(exc).__name__, "message": str(exc)}
        )


def _run_revision_checks(
    document: Any, result: dict[str, Any], previous: Path | None, locked: Path | None
) -> None:
    """Fill ``text_changes`` and ``locked_text`` when their files were given.

    Both compare shown text only and, like the content checks, never change
    ``ok``: a file that cannot be read or checked sets the entry's status to
    ``failed`` and is recorded under ``content_check_errors``, so an empty
    list is never mistaken for a comparison that found nothing.

    Args:
        document: The saved DOCX, open for reading.
        result: The runner's result.
        previous: The earlier DOCX to compare the shown text with, if any.
        locked: The text file of locked paragraphs, if any.
    """
    import content_checks

    if previous is not None:
        entry = result["text_changes"]
        entry.update({"status": "failed", "path": str(previous)})
        try:
            entry["sha256"] = _sha256(previous)
            from docx import Document

            from docx_audit import audit_file

            unsafe = [
                issue
                for issue in audit_file(str(previous)).issues
                if issue.startswith("XML part cannot be read safely")
            ]
            if unsafe:
                raise ValueError("; ".join(unsafe))
            entry["changes"] = content_checks.text_changes(Document(str(previous)), document)
            entry["status"] = "compared"
        except Exception as exc:  # an advisory list never decides `ok`
            result["content_check_errors"].append(
                {"check": "text_changes", "code": type(exc).__name__, "message": str(exc)}
            )
    if locked is not None:
        entry = result["locked_text"]
        entry.update({"status": "failed", "path": str(locked)})
        try:
            entry["sha256"] = _sha256(locked)
            from input_safety import read_input_file

            entry["findings"], entry["checked"] = content_checks.locked_text(
                document, read_input_file(locked).decode("utf-8-sig")
            )
            entry["status"] = "checked"
        except Exception as exc:  # an advisory list never decides `ok`
            result["content_check_errors"].append(
                {"check": "locked_text", "code": type(exc).__name__, "message": str(exc)}
            )


def _run_prose_style(
    document: Any, result: dict[str, Any], locked: Path | None, house_texts: list[str]
) -> None:
    """Fill ``prose_style``: genre-neutral wording points, as advice only.

    Locked wording and the house wording the renderer wrote are not the
    author's to rewrite and are not read. Like the content checks, the list
    never changes ``ok``; an error is recorded under ``content_check_errors``.

    Args:
        document: The saved DOCX, open for reading.
        result: The runner's result.
        locked: The text file of locked paragraphs, if any.
        house_texts: House wording of the rendered document.
    """
    try:
        from prose_checks import prose_style

        excluded = list(house_texts)
        if locked is not None and result["locked_text"]["status"] == "checked":
            from input_safety import read_input_file

            excluded.append(read_input_file(locked).decode("utf-8-sig"))
        result["prose_style"] = prose_style(document, excluded)
    except Exception as exc:  # an advisory list never decides `ok`
        result["content_check_errors"].append(
            {"check": "prose_style", "code": type(exc).__name__, "message": str(exc)}
        )


_DECLARED_CHECKS = {"term_groups": "term_variants", "required": "required_items"}


def _unique_check_keys(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    """Refuse a key written twice anywhere in a declared-checks file."""
    values: dict[str, Any] = {}
    for key, value in pairs:
        if key in values:
            raise ValueError(f"Duplicate key in document checks: {key}")
        values[key] = value
    return values


def _run_declared_checks(document: Any, result: dict[str, Any], checks: Path | None) -> None:
    """Fill ``term_variants`` and ``required_items`` from a declared-checks file.

    The file is a JSON object with ``term_groups`` and ``required``, either
    or both. Only what it declares is read. Like the content checks, neither
    list changes ``ok``: a file that cannot be read, a key the runner does
    not know or a declaration of the wrong shape sets the status of the
    entries concerned to ``failed`` and is recorded under
    ``content_check_errors``.

    Args:
        document: The saved DOCX, open for reading.
        result: The runner's result.
        checks: The declared-checks file, if any.
    """
    if checks is None:
        return
    import content_checks

    def failed(check: str, exc: Exception) -> None:
        result["content_check_errors"].append(
            {"check": check, "code": type(exc).__name__, "message": str(exc)}
        )

    entries = [result[name] for name in _DECLARED_CHECKS.values()]
    for entry in entries:
        entry.update({"status": "failed", "path": str(checks)})
    try:
        digest = _sha256(checks)
        from input_safety import read_input_file

        declared = json.loads(
            read_input_file(checks).decode("utf-8-sig"), object_pairs_hook=_unique_check_keys
        )
        if not isinstance(declared, dict):
            raise ValueError("Document checks must be a JSON object")
        unknown = sorted(set(declared) - set(_DECLARED_CHECKS))
        if unknown:
            raise ValueError("Unknown document checks: " + ", ".join(unknown))
    except Exception as exc:  # an advisory list never decides `ok`
        failed("document_checks", exc)
        return
    for key, name in _DECLARED_CHECKS.items():
        entry = result[name]
        entry["sha256"] = digest
        if key not in declared:
            entry["status"] = "not_declared"
            continue
        try:
            entry["findings"], entry["checked"] = getattr(content_checks, name)(
                document, declared[key]
            )
            entry["status"] = "checked"
        except Exception as exc:  # an advisory list never decides `ok`
            failed(name, exc)


class _JsonArgumentParser(argparse.ArgumentParser):
    def error(self, message: str) -> Never:
        raise ValueError(message)


def main(argv: Sequence[str] | None = None) -> int:
    """Print one JSON result and return zero only for a successful strict render.

    Args:
        argv: Optional CLI arguments for embedded invocation and tests.

    Returns:
        Zero on success, one on conversion failure, two on invalid CLI arguments.
    """
    parser = _JsonArgumentParser(description=__doc__)
    parser.add_argument("source")
    parser.add_argument("--output-dir", required=True)
    parser.add_argument("--profile")
    parser.add_argument("--expected-terms")
    parser.add_argument("--previous-docx")
    parser.add_argument("--locked-text")
    parser.add_argument("--document-checks")
    try:
        arguments = parser.parse_args(argv)
    except ValueError as exc:
        result = {
            "ok": False,
            "status": "failed",
            "stage": "arguments",
            "diagnostics": [{"code": "invalid_arguments", "message": str(exc)}],
            "audit": None,
            "visual_review": "not_performed",
        }
        print(json.dumps(result, ensure_ascii=True))
        return 2
    result = render_document(
        arguments.source,
        arguments.output_dir,
        arguments.profile,
        arguments.expected_terms,
        arguments.previous_docx,
        arguments.locked_text,
        arguments.document_checks,
    )
    # ASCII-escaped JSON is lossless, even when a Windows caller captures a legacy code page.
    print(json.dumps(result, ensure_ascii=True))
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
