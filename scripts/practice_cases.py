"""Materialise fictional training jobs with independently declared expected amounts."""

import argparse
import json
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parents[1]
DATE = "2026-09-30"
FIELDS = {
    "dcm": ("bonds", "private_debt", "loans", "total", "public_share"),
    "credit": ("debt", "cash", "ebitda", "net_debt", "leverage"),
    "pf": ("sales", "cost", "facility", "surplus", "ltc"),
    "securitization": ("pool", "senior", "reserve", "excess", "buffer"),
    "acquisition": ("price", "equity", "ebitda", "funding", "multiple"),
    "performance": ("prior_revenue", "revenue", "operating_profit", "growth", "margin"),
}


def _book(path: Path, keys: tuple[str, ...], values: list[int]) -> None:
    """A minimal editable workbook. No macros, external references or formula caches."""
    spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    package = "http://schemas.openxmlformats.org/package/2006"
    mime = "application/vnd.openxmlformats-officedocument.spreadsheetml"
    rows = [
        '<row r="1"><c r="A1" t="inlineStr"><is><t>항목</t></is></c>'
        '<c r="B1" t="inlineStr"><is><t>금액 (억원)</t></is></c></row>'
    ]
    for index, (key, value) in enumerate(zip(keys[:3], values, strict=True), 2):
        rows.append(
            f'<row r="{index}"><c r="A{index}" t="inlineStr"><is><t>{key}</t></is></c>'
            f'<c r="B{index}"><v>{value}</v></c></row>'
        )
    rows.append('<row r="6"><c r="A6" t="inlineStr"><is><t>INTERNAL_ONLY_TEST</t></is></c></row>')
    with ZipFile(path, "x", ZIP_DEFLATED) as z:
        z.writestr(
            "[Content_Types].xml",
            f'<Types xmlns="{package}/content-types"><Default Extension="rels" '
            'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{mime}.sheet.main+xml"/>'
            f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{mime}.worksheet+xml"/></Types>',
        )
        for name, kind, target in [
            ("_rels/.rels", "officeDocument", "xl/workbook.xml"),
            ("xl/_rels/workbook.xml.rels", "worksheet", "worksheets/sheet1.xml"),
        ]:
            z.writestr(
                name,
                f'<Relationships xmlns="{package}/relationships"><Relationship Id="rId1" '
                f'Type="{office}/{kind}" Target="{target}"/></Relationships>',
            )
        z.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{spreadsheet}" xmlns:r="{office}"><sheets>'
            '<sheet name="검토" sheetId="1" r:id="rId1"/></sheets></workbook>',
        )
        z.writestr(
            "xl/worksheets/sheet1.xml",
            f'<worksheet xmlns="{spreadsheet}"><cols><col min="1" max="2" width="28" '
            f'customWidth="1"/></cols><sheetData>{"".join(rows)}</sheetData></worksheet>',
        )


def _save[T](path: Path, value: T) -> None:
    text = value if isinstance(value, str) else json.dumps(value, ensure_ascii=False, indent=2)
    with path.open("x", encoding="utf-8") as stream:
        stream.write(text + "\n")


def materialize(output: Path) -> None:
    if output.resolve().is_relative_to(ROOT):
        raise PermissionError("실습 파일은 프로젝트 폴더 밖에 저장하세요.")
    cases = json.loads((ROOT / "samples/design/cases.json").read_text("utf-8"))
    output.mkdir(parents=True, exist_ok=False)
    for (
        name,
        subject,
        kind,
        values,
        totals,
        update,
        revised,
        action,
        risk,
        response,
        pending,
    ) in cases:
        job = output / name
        source, proof = job / "원자료", job / "검증기준"
        source.mkdir(parents=True)
        proof.mkdir()
        keys = FIELDS[kind]
        _book(source / "재무제표.xlsx", keys, values)
        _book(source / "수정.xlsx", keys, [update, *values[1:]])
        _save(source / "거래개요.md", f"# {subject} (가상)\n\n{action}\n\n{risk}: {response}")
        _save(source / "주요조건표.md", f"기준일: {DATE}\n\n{pending}: 미확정\n\n단위: 억원")
        _save(
            job / "작성요청.txt",
            f"{subject}의 {action} 자료를 작성하고 {pending}은 미확정으로 남기세요.",
        )
        _save(job / "수정요청.txt", f"검토!B2를 {update}억원으로 변경하고 다른 조건은 유지하세요.")
        _save(proof / "확정문구.txt", f"결정 요청 · {action} 여부를 결정해 주십시오.")
        _save(proof / "필수항목.json", {"required": [action, risk, response, pending]})
        _save(proof / "확정수치.json", dict(zip(keys, values + totals, strict=True)))
        _save(
            proof / "수정수치.json", dict(zip(keys, [update, *values[1:], *revised], strict=True))
        )
        purpose = "executive" if kind == "performance" else kind
        _save(
            job / "구성.json",
            {
                "purpose": purpose,
                "pages": 2,
                "basis": "연결"
                if kind in {"credit", "performance", "acquisition"}
                else "거래 기준",
                "request": f"{action} 여부를 결정해 주십시오.",
                "metrics": [keys[0], *keys[3:]],
                "paired": True,
                "conditions": [[pending, "[확인 필요: 서면 회신]", "주요조건표"]],
                "risks": [[risk, "세부 조건 재검토 필요", response]],
                "checklist": [[pending, "회신 대기", "확인 전 확정 금지"]],
                "appendix": [
                    ["검토용 재무제표", DATE, "재무 수치"],
                    ["거래개요", DATE, "확인 범위"],
                ],
            },
        )
        for filename, baseline in [
            ("최초", totals),
            ("수정", revised),
            ("오류", [99999, totals[1]]),
        ]:
            units = [
                "%" if kind == "performance" else "억원",
                "배" if kind in {"credit", "acquisition"} else "%",
            ]
            brief = {
                "template": kind,
                "subject": subject,
                "as_of": DATE,
                "unit": "억원",
                "sources": {
                    "model": {"name": f"{subject} 검토자료(가상)", "as_of": DATE},
                    "check": {"name": "별도 검산표", "as_of": DATE},
                },
                "inputs": {
                    k: {"source": "model", "unit": "억원", "sheet": "검토", "cell": f"B{i}"}
                    for i, k in enumerate(keys[:3], 2)
                },
                "compare": {
                    k: {"source": "check", "location": k, "value": str(value), "unit": unit}
                    for k, value, unit in zip(keys[3:], baseline, units, strict=True)
                },
            }
            _save(job / f"{filename}.json", brief)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", type=Path, required=True)
    materialize(parser.parse_args().output_dir)
