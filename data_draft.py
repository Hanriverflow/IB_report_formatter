"""Build ordinary tagged Markdown and numeric chart data from one calculation."""

from dataclasses import dataclass
from typing import Final

import yaml

from data_metrics import Calculation
from data_spec import Brief, DataError
from data_units import Figure
from report_layout import BLOCKS, PURPOSES, Presentation, literal, pipe


@dataclass(frozen=True, slots=True)
class Template:
    title: str
    summary: str
    analysis: str
    follow_up: str
    caption: str
    chart_title: str
    rows: tuple[tuple[str, str], ...]
    plot: tuple[str, ...]


@dataclass(frozen=True, slots=True)
class Draft:
    markdown: str
    statements: tuple[str, ...]
    plotted: tuple[str, ...]


_TEMPLATES: Final = {
    "pf": Template(
        "부동산 PF 검토",
        "예상 사업수지 차액은 {surplus}입니다. 총사업비 대비 금융한도는 {ltc}입니다.",
        "예상 분양수입은 {sales}, 총사업비는 {cost}, 금융한도는 {facility}입니다.",
        "인허가 진행 상황과 분양대금 입금 시기를 확인하세요. 사업수지 차액은 즉시 사용 가능한 현금이 아닙니다.",
        "예상 사업수지와 금융한도",
        "분양수입과 총사업비",
        (
            ("sales", "예상 분양수입"),
            ("cost", "총사업비"),
            ("facility", "금융한도"),
            ("surplus", "사업수지 차액"),
            ("ltc", "한도 / 사업비"),
        ),
        ("sales", "cost"),
    ),
    "securitization": Template(
        "유동화 검토",
        "기초자산과 선순위 발행액의 차이는 {excess}입니다. 이 차이에 별도 예치금을 더한 금액은 선순위의 {buffer}입니다.",
        "기초자산은 {pool}, 선순위 발행액은 {senior}, 별도 예치금은 {reserve}입니다.",
        "예치금이 기초자산에 중복 포함되지 않았는지 확인하세요. 표시 비율은 약정상 신용보강률과 다를 수 있습니다.",
        "기초자산과 별도 예치금",
        "자산과 선순위 규모",
        (
            ("pool", "기초자산"),
            ("senior", "선순위 발행액"),
            ("reserve", "별도 예치금"),
            ("excess", "자산 차액"),
            ("buffer", "선순위 대비 여유"),
        ),
        ("pool", "senior"),
    ),
    "acquisition": Template(
        "인수금융 검토",
        "출자금 차감 후 필요 조달액은 {funding}입니다. EBITDA 대비 필요 조달액은 {multiple}입니다.",
        "인수가격은 {price}, 출자금은 {equity}, 대상회사 EBITDA는 {ebitda}입니다.",
        "거래비용과 기존 차입금 상환 조건을 별도로 확인하세요. 표시 배수는 인수 후 총차입금 배수가 아닙니다.",
        "인수 자금 조달 내역",
        "출자금과 필요 조달액",
        (
            ("price", "인수가격"),
            ("equity", "출자금"),
            ("funding", "필요 조달액"),
            ("ebitda", "EBITDA"),
            ("multiple", "조달액 / EBITDA"),
        ),
        ("equity", "funding"),
    ),
    "dcm": Template(
        "회사채 차환 검토",
        "만기 도래액은 총 {total}입니다. 이 중 공모 회사채 비중은 {public_share}입니다.",
        "공모 회사채 {bonds} 외에 사모사채·CP {private_debt}, 은행 차입 {loans}의 상환 일정도 확인해야 합니다.",
        "만기액은 차환 필요액과 다릅니다. 상환일별 가용 현금과 인출 가능한 약정한도를 먼저 대조하세요.",
        "만기 도래액 및 구성비",
        "조달 수단별 만기 도래액",
        (
            ("bonds", "공모 회사채"),
            ("private_debt", "사모사채·CP"),
            ("loans", "은행 차입"),
            ("total", "합계"),
            ("public_share", "공모 회사채 비중"),
        ),
        ("bonds", "private_debt", "loans"),
    ),
    "credit": Template(
        "차입 부담 검토",
        "순차입금은 {net_debt}입니다. EBITDA 대비 순차입금은 {leverage}입니다.",
        "총차입금은 {debt}, 현금성자산은 {cash}, EBITDA는 {ebitda}입니다.",
        "현금성자산에 사용이 제한된 예금이 있는지, EBITDA에 일회성 이익이 포함됐는지 확인하세요.",
        "순차입금 및 상환 부담",
        "현금성자산 차감 전후 차입금",
        (
            ("debt", "총차입금"),
            ("cash", "현금성자산"),
            ("net_debt", "순차입금"),
            ("ebitda", "EBITDA"),
            ("leverage", "순차입금 / EBITDA"),
        ),
        ("debt", "cash", "net_debt"),
    ),
    "performance": Template(
        "영업 실적 검토",
        "당기 매출은 {revenue}입니다. 전기 대비 매출 증감률은 {growth}, 영업이익률은 {margin}입니다.",
        "전기 매출은 {prior_revenue}, 당기 영업이익은 {operating_profit}입니다.",
        "전기와 당기의 집계 기간과 연결 범위가 같은지 확인하고, 일회성 손익은 구분해서 검토하세요.",
        "매출 증감 및 수익성",
        "전기와 당기 매출 비교",
        (
            ("prior_revenue", "전기 매출"),
            ("revenue", "당기 매출"),
            ("operating_profit", "당기 영업이익"),
            ("growth", "매출 증감률"),
            ("margin", "영업이익률"),
        ),
        ("prior_revenue", "revenue"),
    ),
}


def _reference(key: str, figure: Figure) -> str:
    token = "{{" + key + "}}"
    return "USD " + token if figure.unit == "USD" else token + figure.unit


def _chart(template: Template, brief: Brief, calc: Calculation) -> str:
    labels = dict(template.rows)
    series = [calc.figures[key] for key in template.plot]
    if any(figure.unit != brief.unit for figure in series):
        raise DataError("차트에는 같은 단위의 금액만 넣을 수 있습니다.")
    places = max(len(figure.text.partition(".")[2]) for figure in series)
    chart = {
        "chart_type": "hbar",
        "title": template.chart_title,
        "subtitle": f"단위: {brief.unit} · 기준일: {brief.as_of}",
        "labels": [labels[key] for key in template.plot],
        "series": [{"name": "금액", "values": [figure.chart_number for figure in series]}],
        "number_format": f",.{places}f",
        "source": _source(brief),
    }
    return yaml.safe_dump(chart, allow_unicode=True, sort_keys=False, width=1000)


def _source(brief: Brief) -> str:
    used = {item.source for item in brief.inputs.values()}
    return ", ".join(label for key, label in brief.sources.items() if key in used)


def draft(
    brief: Brief,
    calc: Calculation,
    presentation: Presentation | None = None,
    *,
    branded: bool = False,
) -> Draft:
    """Produce a normal ib-memo draft, with no embedded Excel locations or paths."""
    template = _TEMPLATES[brief.template]
    terms = {key: figure.text for key, figure in calc.figures.items()}
    references = {key: _reference(key, figure) for key, figure in calc.figures.items()}
    labels = {key: figure.label for key, figure in calc.figures.items()}
    title = f"{brief.subject} {template.title}"
    table: dict[str, str | list[str] | list[int]] = {
        "type": "financial",
        "caption": template.caption,
        "columns": ["text", "number", "text"],
        "as_of": str(brief.as_of),
        "source": literal(_source(brief)),
    }
    if brief.template == "dcm":
        table.update(total_rows=[4], total_tolerance="exact")
    specs = [table]
    metadata: dict[str, object] = {
        "profile": "ib-memo",
        "title": title,
        "charts": True,
        "terms": terms,
        "checks": list(calc.checks),
        "tables": specs,
    }
    if branded:
        metadata["house"] = "institution.yaml"
    if presentation:
        layout = presentation.layout
        if layout.purpose not in (brief.template, "executive", "proposal", "investment", "company"):
            raise DataError("업무 목적과 재무 산식의 종류가 일치하지 않습니다.")
        if layout.disclaimer and not branded:
            raise DataError("고객 제안서는 기관 고지 패키지가 필요합니다.")
        title = f"{brief.subject} {PURPOSES[layout.purpose][0]}"
        metadata.update(
            title=title,
            profile=layout.profile,
            layout={"cover": layout.cover, "toc": layout.toc, "disclaimer": layout.disclaimer},
        )
    # Written as it is: the engine drops this heading only when it equals the title.
    lines = [f"# {title}", "## Executive Summary"]
    if presentation:
        basis = "[확인 필요: 기준]" if presentation.basis == "미확정" else presentation.basis
        lines.append(f"**결정 요청** · {literal(presentation.request)}")
        if presentation.conclusion:
            lines.append(f"**핵심 판단** · {literal(presentation.conclusion)}")
        lines.append(f"**기준일** {brief.as_of}  ·  {basis}  ·  {literal(_source(brief))}")
        names = dict(template.rows)
        lines.append(
            pipe(
                [
                    tuple(names[key] for key in presentation.metrics),
                    tuple(references[key] for key in presentation.metrics),
                ]
            )
        )
        specs.insert(0, {"columns": ["text"] * len(presentation.metrics)})
        if presentation.paired:
            metadata["paired_table"] = 2
    lines.extend(
        [template.summary.format_map(references), template.analysis.format_map(references)]
    )
    rows = ["| 항목 | 수치 | 단위 |", "|---|---:|:---:|"]
    for key, name in template.rows:
        rows.append(f"| {name} | {{{{{key}}}}} | {calc.figures[key].unit} |")
    lines.extend(
        [
            "\n".join(rows),
            f"```chart\n{_chart(template, brief, calc)}```",
            "## 추가 확인 사항",
            template.follow_up,
        ]
    )
    if presentation:
        for name, items in presentation.blocks:
            heading, labels_row = BLOCKS[name]
            if name == "appendix" and presentation.layout.pages > 15:
                lines.append("## ---")
            written = [tuple(literal(cell) for cell in row) for row in items]
            lines.extend([f"## {heading}", pipe([labels_row, *written])])
            specs.append({"columns": ["text"] * len(labels_row)})
    header = yaml.safe_dump(metadata, allow_unicode=True, sort_keys=False, width=1000)
    lines.insert(0, f"---\n{header}---")
    return Draft(
        "\n\n".join(lines) + "\n",
        (template.summary.format_map(labels), template.analysis.format_map(labels)),
        template.plot,
    )
