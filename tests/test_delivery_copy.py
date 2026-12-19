"""Verify what actually leaves the machine, including non-visible DOCX parts."""

import json
from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document

from docx_audit import inspect_terms
from md_to_word import build_parser, run_conversion
from scripts import agent_render

OFFER = """---
profile: ib-memo
title: 가상 제안서
company: 가상금융
analyst: 예시부서
version: "v3"
terms:
  quote: "100억원"
  internal_cost: "97억원"
  margin: "3억원"
checks: ["quote = internal_cost + margin"]
---
제안 금액은 {{quote}}입니다.
"""


def assert_external(path: Path) -> None:
    with ZipFile(path) as package:
        parts = b"\n".join(package.read(name) for name in package.namelist())
        assert b"ibrep.checks" not in parts
        assert b"ibrep.term." not in parts and b"ibrep:term:" not in parts
        assert b"internal_cost" not in parts and "97억원".encode() not in parts
        assert b'"margin"' not in package.read("docProps/custom.xml")
        assert b"v3" in package.read("docProps/custom.xml")
    doc = Document(path)
    assert "제안 금액은 100억원입니다." in [p.text for p in doc.paragraphs]
    assert inspect_terms(doc) is None


@pytest.mark.parametrize("flag", ["--no-term-tags", "--external", "yaml"])
def test_delivery_has_no_private_calculation_even_when_body_uses_only_total(
    tmp_path: Path, flag: str
) -> None:
    source, target = tmp_path / "quote.md", tmp_path / "quote.docx"
    tags = "false" if flag == "yaml" else "true"
    source.write_text(OFFER.replace("terms:", f"layout: {{term_tags: {tags}}}\nterms:"), "utf-8")
    flags = [] if flag == "yaml" else [flag]
    args = build_parser().parse_args([str(source), str(target), *flags])
    assert run_conversion(source, args) == 0
    assert_external(target)


def test_runner_delivery_keeps_internal_original_and_rejects_invalid_source(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    source = tmp_path / "offer.md"
    source.write_text(OFFER, "utf-8")
    internal = agent_render.render_document(str(source), str(tmp_path / "internal"))
    original = Path(internal["output"]["path"])
    before = original.read_bytes()
    assert internal["audit"]["terms"]["failed_checks"] == []
    with ZipFile(original) as package:
        assert b"internal_cost" in package.read("docProps/custom.xml")
    args = [str(source), "--external", "--output-dir"]
    assert agent_render.main([*args, str(tmp_path / "external")]) == 0
    printed = json.loads(capsys.readouterr().out)
    assert_external(Path(printed["output"]["path"]))
    assert original.read_bytes() == before
    source.write_text(OFFER.replace("97억원", "90억원"), "utf-8")
    assert agent_render.main([*args, str(tmp_path / "failed")]) == 1
    assert "Check failed" in capsys.readouterr().out
    assert not list((tmp_path / "failed").glob("*.docx"))


def test_external_cli_cannot_skip_failed_checks(tmp_path: Path) -> None:
    source, target = tmp_path / "bad.md", tmp_path / "bad.docx"
    source.write_text(OFFER.replace("97억원", "90억원"), "utf-8")
    args = build_parser().parse_args([str(source), str(target), "--external"])
    assert run_conversion(source, args) == 1
    assert not target.exists()


def test_external_default_and_explicit_names_never_replace_an_existing_report(
    tmp_path: Path,
) -> None:
    source = tmp_path / "offer.md"
    source.write_text(OFFER, "utf-8")
    internal = source.with_suffix(".docx")
    internal.write_bytes(b"previous report")
    external = tmp_path / "offer-external.docx"
    for args in ([], [str(internal)], [str(external)]):
        assert (
            run_conversion(source, build_parser().parse_args([str(source), *args, "--external"]))
            == 0
        )
    assert internal.read_bytes() == b"previous report"
    assert external.exists()
    copies = set(tmp_path.glob("*.docx")) - {internal}
    assert len(copies) == 3
    for copy in copies:
        assert_external(copy)
