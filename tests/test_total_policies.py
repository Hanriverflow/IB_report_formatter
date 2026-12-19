"""Per-table arithmetic policies and explicit currencies in declared totals."""

from pathlib import Path

import pytest

from numeric_checks import check_total_rows, read_cell_number, read_quantity
from scripts.agent_render import render_document


def render(tmp_path: Path, table: str, policy: str = "", rows: str = "[3]") -> dict:
    source = tmp_path / "draft.md"
    option = f"    total_tolerance: {policy}\n" if policy else ""
    source.write_text(
        "---\nprofile: business-report\ntitle: 예산\ntables:\n"
        "  - type: financial\n    columns: [text, money, number]\n"
        f"    total_rows: {rows}\n{option}---\n\n"
        "|구분|금액|비교|\n|---|---|---|\n" + table,
        encoding="utf-8",
    )
    return render_document(str(source), str(tmp_path / "result"))


@pytest.mark.parametrize(
    ("policy", "allowed"),
    [
        ("", "150,000,000,000원"),
        ("legacy", None),
        ("rounded", "150,000,000,000원"),
        ("exact", "0원"),
        ("truncated", "200,000,000,000원"),
        ("200000000000", None),
        ("0.25", "0.25원"),
    ],
)
def test_display_steps(tmp_path: Path, policy: str, allowed: str | None) -> None:
    table = "|가|0.5조원|1|\n|나|1.2조원|2|\n|합계|1.9조원|3|\n"
    result = render(tmp_path, table, policy)
    assert result["ok"] and not result["content_check_errors"]
    assert result["table_totals_checked"] == 2
    if allowed is None:
        assert result["table_totals"] == []
    else:
        (item,) = result["table_totals"]
        assert item["sum"] == "1,700,000,000,000원"
        assert item["tolerance"] == allowed


@pytest.mark.parametrize("policy", ["true", "-1", ".nan", ".inf", "null", "[]", "loose"])
def test_invalid_policy_rejected(tmp_path: Path, policy: str) -> None:
    result = render(tmp_path, "|a|1|1|\n|b|2|2|\n|합계|3|3|\n", policy)
    assert not result["ok"] and "total_tolerance" in str(result["diagnostics"])


def test_policy_does_not_select_rows(tmp_path: Path) -> None:
    result = render(tmp_path, "|a|1|1|\n|b|2|2|\n|합계|3|3|\n", "exact", "[]")
    assert not result["ok"] and "total_rows" in str(result["diagnostics"])


def test_currency_totals(tmp_path: Path) -> None:
    table = "|가|USD 1,000|KRW 100|\n|나|US$200|₩50|\n|합계|USD 1,350|150원|\n"
    result = render(tmp_path, table)
    assert result["ok"] and result["table_totals_checked"] == 2
    (item,) = result["table_totals"]
    assert item["column"] == 2 and item["sum"] == "USD 1,200"
    assert item["difference"] == "USD 150"


@pytest.mark.parametrize("total", ["EUR 12", "12(E)", "12%", "12<sup>1</sup>", "12"])
def test_skipped_total_beside_passing_total(tmp_path: Path, total: str) -> None:
    result = render(tmp_path, f"|가|10|-|\n|나|2||\n|합계|12|{total}|\n")
    assert result["ok"] and result["table_totals_checked"] == 1
    (item,) = result["table_totals"]
    assert item["kind"] == "unreadable" and item["column"] == 3 and item["at_row"] == 3


@pytest.mark.parametrize("other", ["₩100", "KRW 100", "100", "USD 100원"])
def test_no_currency_assumptions(other: str) -> None:
    found, checked = check_total_rows([["$100"], [other], ["USD 200"]], [3])
    assert checked == 0 and found[0]["kind"] == "unreadable"
    assert check_total_rows([["$100"], ["(US$50)"], ["USD 50"]], [3]) == ([], 1)
    for reader in (read_quantity, read_cell_number):
        with pytest.raises(ValueError):
            reader("USD 100")


def test_mixed_precision_and_signed_truncation() -> None:
    found, _ = check_total_rows([["1.2"], ["2.30"], ["5"]], [3], total_tolerance="rounded")
    assert found[0]["tolerance"] == "0.555"
    for sign in ("", "-"):
        rows = [[sign + "1"], [sign + "2"], [sign + "4"]]
        assert check_total_rows(rows, [3], total_tolerance="truncated") == ([], 1)
        rows[-1] = [sign + "2"]
        found, _ = check_total_rows(rows, [3], total_tolerance="truncated")
        assert found[0]["tolerance"] == "1"
