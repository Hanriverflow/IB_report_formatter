"""Review changes the earlier paragraph comparator could not distinguish."""

import json
from hashlib import sha256
from pathlib import Path
from time import perf_counter

import pytest

from data_spec import Json
from revision_history import History
from revision_review import Material, Request, review
from revision_sources import EvidenceError
from revision_tables import Cell, table_changes
from scripts.agent_render import render_document
from scripts.data_report import generate
from scripts.review_revision import main
from tests.test_identifier_shapes import not_corporate

CHART = """## 만기 구조

```chart
id: fig-maturity
type: bar
title: 만기
labels: ["2027", "2028"]
series: [{name: 만기액, values: [3400, 4700]}]
```

## 확정 조건

별도 서면으로 체결합니다.
"""


def render(root: Path, name: str, text: str) -> Material:
    folder = root / name
    source = folder.with_suffix(".md")
    source.write_text(
        "---\nprofile: ib-memo\ncharts: true\ntitle: 가상 검토\n---\n\n# 가상 검토\n\n" + text,
        encoding="utf-8",
    )
    result = render_document(str(source), str(folder))
    assert result["ok"], result["diagnostics"]
    return Material(folder, source)


@pytest.fixture
def charts(tmp_path: Path) -> tuple[Material, Material]:
    return render(tmp_path, "old", CHART), render(tmp_path, "new", CHART.replace("4700", "2700"))


def record(history: History) -> dict[str, Json]:
    return json.loads((history.folder / "revision.json").read_text("utf-8"))


def test_chart_changes_even_when_wording_does_not(
    tmp_path: Path, charts: tuple[Material, Material]
) -> None:
    old, new = charts
    history = History(tmp_path, "maturity", 1)
    review(Request(new, old), history)
    report = record(history)
    assert report["text_changes"] == []
    picture, number = report["chart_changes"]["changes"]
    assert picture["kind"] == "picture"
    assert (number["ref"], number["series"], number["category"]) == (
        "fig-maturity",
        "만기액",
        "2028",
    )
    assert (number["before"], number["after"]) == (4700, 2700)


def test_docx_only_does_not_claim_data_comparison(
    tmp_path: Path, charts: tuple[Material, Material]
) -> None:
    old, new = (Material(m.path / "document.docx") for m in charts)
    history = History(tmp_path, "picture", 1)
    result = review(Request(new, old), history)
    assert "원고 수치 미비교" in result["summary"]
    report = record(history)
    assert report["chart_changes"]["status"] == "pictures_only"
    assert report["chart_changes"]["changes"][0]["kind"] == "picture"
    assert report["source_impact"]["status"] == "unavailable"
    assert report["pages"]["status"] == "not_requested"


def test_row_and_column_insertions_preserve_real_cell_coordinates(tmp_path: Path) -> None:
    old = render(tmp_path, "old", "|구분|금액|\n|---|---|\n|A|12|\n|B|45|\n")
    new = render(tmp_path, "new", "|구분|비고|금액|\n|---|---|---|\n|A||12|\n|C||10|\n|B||55|\n")
    history = History(tmp_path, "cells", 1)
    review(Request(new, old), history)
    changes = record(history)["table_changes"]
    assert {"kind": "row_added", "table": 1, "row": 3} in changes
    assert {"kind": "column_added", "table": 1, "column": 2} in changes
    (cell,) = [c for c in changes if "before" in c and "after" in c]
    assert (cell["row"], cell["column"], cell["after"]) == (4, 3, "55")
    assert (cell["previous_row"], cell["previous_column"], cell["before"]) == (3, 2, "45")


def test_tall_to_wide_compares_only_real_cells() -> None:
    size = 20_000
    cell = Cell("같은 값")
    column, row = ((cell,),) * size, ((cell,) * size,)
    started = perf_counter()
    changes = table_changes([column], [row])
    assert perf_counter() - started < 5
    assert len(changes) == 4 * (size - 1)
    assert sum(c["kind"] == "cell" for c in changes) == 2 * (size - 1)


def test_masked_table_and_closed_area_do_not_leak(tmp_path: Path) -> None:
    number = not_corporate("900101", "1")
    base = "## 공개\n\n본문\n\n## 보호\n\n|대상|정보|\n|---|---|\n|가|내용|\n"
    old = render(tmp_path, "old", base)
    new = render(tmp_path, "new", base.replace("내용", number))
    policy = tmp_path / "policy.json"
    policy.write_text('{"editable_headings":["공개"]}', "utf-8")
    history = History(tmp_path, "privacy", 1)
    result = review(Request(new, old, policy), history)
    assert result["status"] == "hold" and "보호" not in result["summary"]
    assert record(history)["scope"]["violations"] == [{"kind": "outside_section", "section": 2}]
    text = (history.folder / "revision.json").read_text("utf-8")
    assert "90****-*******" in text and number not in text


def test_numeric_chart_values_cannot_bypass_identifier_masking(tmp_path: Path) -> None:
    number = not_corporate("900101", "1").replace("-", "")
    old = render(tmp_path, "old", CHART)
    new = render(tmp_path, "new", CHART.replace("4700", number))
    history = History(tmp_path, "sensitive", 1)
    review(Request(new, old), history)
    text = (history.folder / "revision.json").read_text("utf-8")
    assert number not in text and "90***********" in text


def test_merged_cells_with_identical_wording_are_not_ignored(tmp_path: Path) -> None:
    files = []
    for name, marker in [("old", ""), ("new", "<<")]:
        path = tmp_path / f"{name}.md"
        path.write_text(
            "---\nprofile: business-report\ntables: [{spans: true}]\n---\n"
            f"| 이름 | 내용 | 추가 |\n|---|---|---|\n| 항목 | 내용 |{marker}|\n",
            "utf-8",
        )
        folder = tmp_path / name
        assert render_document(str(path), str(folder))["ok"]
        files.append(Material(folder, path))
    history = History(tmp_path, "merges", 1)
    review(Request(files[1], files[0]), history)
    changes = record(history)["table_changes"]
    assert [(c["row"], c["column"], c["new_span"]) for c in changes] == [
        (2, 2, [2, ""]),
        (2, 3, [0, ""]),
    ]


def test_locked_whole_paragraph_cannot_be_relocated(tmp_path: Path) -> None:
    old = render(tmp_path, "old", "## 개요\n\n확정한 문구입니다.\n\n## 조건\n\n다른 문장입니다.")
    new = render(tmp_path, "new", "## 개요\n\n다른 문장입니다.\n\n## 조건\n\n확정한 문구입니다.")
    policy = tmp_path / "policy.json"
    policy.write_text(
        '{"editable_headings":["개요","조건"],"locked":[{"heading":"개요","text":"확정한 문구입니다."}]}',
        "utf-8",
    )
    history = History(tmp_path, "locked", 1)
    assert review(Request(new, old, policy), history)["status"] == "hold"
    assert record(history)["scope"]["violations"] == [{"kind": "locked_paragraph", "rule": 1}]


def test_chart_outside_editable_area_is_protected(
    tmp_path: Path, charts: tuple[Material, Material]
) -> None:
    old, new = charts
    policy = tmp_path / "policy.json"
    policy.write_text('{"editable_headings":["확정 조건"]}', "utf-8")
    outcome = review(Request(new, old, policy), History(tmp_path, "restricted", 1))
    assert outcome["status"] == "hold" and "1번 구역" in outcome["summary"]


@pytest.mark.parametrize(
    "rule",
    [
        '{"editable_headings":["없는 제목"]}',
        '{"editable_headings":["중복"]}',
        '{"editable_headings":["개요","개요"]}',
        '{"editable_headings":[],"editable_headings":["개요"]}',
        '{"locked":[]}',
        '{"edit":["개요"]}',
    ],
)
def test_ambiguous_edit_permission_is_not_a_pass(tmp_path: Path, rule: str) -> None:
    doc = render(tmp_path, "doc", "## 개요\n\n본문\n\n## 중복\n\n가\n\n## 중복\n\n나")
    policy = tmp_path / "rules.json"
    policy.write_text(rule, "utf-8")
    history = History(tmp_path, "ambiguous", 1)
    with pytest.raises(ValueError, match="제목|중복|확정 문구|수정 규칙"):
        review(Request(doc, doc, policy), history)
    assert not history.folder.exists()


def test_data_job_traces_inputs_through_derived_terms(tmp_path: Path) -> None:
    source = Path(__file__).resolve().parents[1] / "samples/data/dcm.json"
    data = json.loads(source.read_text("utf-8"))
    data.pop("compare")
    data["sources"].pop("review")
    path = tmp_path / "case.json"
    for name, amount in (("old", "3100"), ("new", "3400")):
        data["inputs"]["bonds"]["value"] = amount
        path.write_text(json.dumps(data), "utf-8")
        generate(path, tmp_path / name, external=True)
    history = History(tmp_path, "dcm", 1)
    review(Request(Material(tmp_path / "new"), Material(tmp_path / "old")), history)
    impact = record(history)["source_impact"]["details"]
    assert impact["bindings"] == ["matched", "matched"]
    assert impact["changed_inputs"] == ["bonds"]
    assert impact["affected"] == ["bonds", "public_share", "total"]
    assert impact["locations"]["bonds"] == ["paragraph:2", "table:1:2:2", "chart:1:1"]
    assert impact["locations"]["total"] == ["paragraph:1", "table:1:5:2"]


def test_version_requires_exact_prior_files_and_cannot_overwrite(tmp_path: Path) -> None:
    first = render(tmp_path, "old", "금액 10")
    second = render(tmp_path, "new", "금액 20")
    h1, h2 = History(tmp_path, "deal", 1), History(tmp_path, "deal", 2)
    review(Request(first), h1)
    original = (h1.folder / "revision.json").read_bytes()
    with pytest.raises(FileExistsError):
        review(Request(second), h1)
    with pytest.raises(EvidenceError, match="직전"):
        review(Request(second, second), h2)
    review(Request(second, first), h2)
    assert record(h2)["history"]["parent_review_sha256"] == sha256(original).hexdigest()
    assert (h1.folder / "revision.json").read_bytes() == original


@pytest.mark.parametrize("which", ["draft", "document"])
def test_changed_file_cannot_match_old_evidence(tmp_path: Path, which: str) -> None:
    current = render(tmp_path, "current", "실적 검토")
    path = current.draft if which == "draft" else current.path / "document.docx"
    assert path is not None
    path.write_bytes(path.read_bytes() + b"!")
    with pytest.raises(EvidenceError, match="해시"):
        review(Request(current), History(tmp_path, "tamper", 1))


@pytest.mark.parametrize("name", ["../wrong", "con", "a/b", "a:bad"])
def test_history_id_cannot_redirect_output(tmp_path: Path, name: str) -> None:
    current = render(tmp_path, "doc", "기준본")
    options = ["--output-dir", str(tmp_path / "out"), "--document-id", name, "--version", "1"]
    assert main([str(current.path), *options]) == 1
    assert not (tmp_path / "out").exists()


def test_a_render_on_hold_keeps_its_review_on_hold(tmp_path: Path) -> None:
    """2026-12-20 review: the tests did not notice the hold being dropped from the review."""
    old = render(tmp_path, "old", "별도 서면으로 체결합니다.")
    new = render(tmp_path, "new", "착공 승인일은 [확인 필요: 서면 회신]입니다.")
    history = History(tmp_path, "hold", 1)
    result = review(Request(new, old), history)
    report = record(history)
    assert (result["status"], report["status"]) == ("hold", "hold")
    assert report["render_readiness"] == "hold"
    assert report["blockers"] == ["작성 단계 보류"]
    clear = History(tmp_path, "clear", 1)
    assert review(Request(old), clear)["status"] == "review_required"
    assert record(clear)["blockers"] == []


@pytest.mark.parametrize("kind", ["nested", "control", "box"])
def test_text_the_block_readers_skip_is_still_protected(tmp_path: Path, kind: str) -> None:
    """2026-12-20 review: a Word edit in a nested table, a block content control or a
    text box under a protected heading was reported as no violation."""
    from docx import Document
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    base = "## 공개\n\n본문 문장입니다.\n\n## 보호\n\n보호 문단입니다.\n\n|대상|정보|\n|---|---|\n|가|내용|\n"
    source = render(tmp_path, "source", base)

    def edited(amount: str) -> Material:
        doc = Document(str(source.path / "document.docx"))
        anchor = next(p for p in doc.paragraphs if p.text == "보호 문단입니다.")._p
        run = f"<w:p><w:r><w:t>숨은 조건 {amount}</w:t></w:r></w:p>"
        if kind == "nested":
            cell = doc.tables[-1].cell(1, 1)
            cell.add_table(rows=1, cols=1).cell(0, 0).text = f"숨은 조건 {amount}"
            cell.add_paragraph("")
        elif kind == "control":
            anchor.addnext(
                parse_xml(f"<w:sdt {nsdecls('w')}><w:sdtContent>{run}</w:sdtContent></w:sdt>")
            )
        else:
            anchor.addnext(
                parse_xml(
                    f'<w:p {nsdecls("w")} xmlns:v="urn:schemas-microsoft-com:vml"><w:r><w:pict>'
                    f'<v:shape id="b1" style="width:200pt;height:40pt"><v:textbox><w:txbxContent>'
                    f"{run}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>"
                )
            )
        path = tmp_path / f"{amount}.docx"
        doc.save(str(path))
        return Material(path)

    policy = tmp_path / "policy.json"
    policy.write_text('{"editable_headings":["공개"]}', "utf-8")
    history = History(tmp_path, "skipped", 1)

    result = review(Request(edited("900억원"), edited("100억원"), policy), history)

    assert record(history)["text_changes"]
    assert record(history)["scope"]["violations"] == [{"kind": "outside_section", "section": 2}]
    assert result["status"] == "hold"
    locked = tmp_path / "locked.json"
    locked.write_text('{"locked":[{"heading":"보호","text":"숨은 조건 100억원"}]}', "utf-8")
    kept = History(tmp_path, "kept", 1)
    assert review(Request(edited("100억원"), edited("100억원"), locked), kept)["status"] != "hold"


@pytest.mark.parametrize("damage", ["deflate", "body"])
def test_a_damaged_document_fails_as_json(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], damage: str
) -> None:
    """2026-12-20 review: a corrupt member or a missing body ended in a traceback."""
    from io import BytesIO
    from zipfile import ZIP_DEFLATED, ZipFile

    source = render(tmp_path, "source", "## 개요\n\n본문 문장입니다.\n").path / "document.docx"
    path = tmp_path / "damaged.docx"
    if damage == "body":
        target = BytesIO()
        with ZipFile(source) as old, ZipFile(target, "w", ZIP_DEFLATED) as new:
            for item in old.infolist():
                blob = old.read(item)
                if item.filename == "word/document.xml":
                    blob = blob.replace(b"w:body", b"w:bodx")
                new.writestr(item, blob)
        path.write_bytes(target.getvalue())
    else:
        raw = bytearray(source.read_bytes())
        with ZipFile(source) as package:
            item = package.getinfo("word/document.xml")
        start = item.header_offset + 30 + len(item.filename.encode()) + 8
        raw[start : start + 64] = bytes(64)
        path.write_bytes(bytes(raw))

    code = main(
        [
            str(path),
            "--output-dir",
            str(tmp_path / "h"),
            "--document-id",
            "damaged",
            "--version",
            "1",
        ]
    )

    assert code == 1 and json.loads(capsys.readouterr().out)["status"] == "failed"
