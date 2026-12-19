"""Closed, unit-aware calculations for three IB briefs. No executable input."""

from collections.abc import Mapping
from dataclasses import dataclass
from decimal import Decimal, localcontext
from typing import Final

from data_excel import Workbook
from data_spec import Brief, DataError
from data_units import PRECISION, Figure, convert
from numeric_checks import evaluate_checks, parse_checks


@dataclass(frozen=True, slots=True)
class Calculation:
    figures: Mapping[str, Figure]
    checks: tuple[str, ...]
    compared: tuple[str, ...]


_REQUIRED: Final = {
    "dcm": ("bonds", "private_debt", "loans"),
    "credit": ("debt", "cash", "ebitda"),
    "performance": ("prior_revenue", "revenue", "operating_profit"),
    "pf": ("sales", "cost", "facility"),
    "securitization": ("pool", "senior", "reserve"),
    "acquisition": ("price", "equity", "ebitda"),
}


def _ratio(numerator: Decimal, denominator: Decimal, unit: str) -> Figure:
    if denominator <= 0:
        raise DataError("비율 분모가 0 이하입니다. 해당 지표를 산출할 수 없습니다.")
    return Figure(numerator * (100 if unit == "%" else 1) / denominator, unit)


def _derive(brief: Brief, figures: dict[str, Figure]) -> tuple[str, ...]:
    """Calculate from raw amounts, never from previously rounded ratios."""
    values = {key: figure.value for key, figure in figures.items()}
    if brief.template == "dcm":
        total = sum(values.values(), Decimal(0))
        figures["total"] = Figure(total, brief.unit)
        figures["public_share"] = _ratio(values["bonds"], total, "%")
        return ("total = bonds + private_debt + loans", "public_share = bonds / total * 100")
    if brief.template == "credit":
        net = values["debt"] - values["cash"]
        figures["net_debt"] = Figure(net, brief.unit)
        figures["leverage"] = _ratio(net, values["ebitda"], "배")
        return ("net_debt = debt - cash", "leverage = net_debt / ebitda")
    if brief.template == "pf":
        figures["surplus"] = Figure(values["sales"] - values["cost"], brief.unit)
        figures["ltc"] = _ratio(values["facility"], values["cost"], "%")
        return ("surplus = sales - cost", "ltc = facility / cost * 100")
    if brief.template == "securitization":
        excess = values["pool"] - values["senior"]
        figures["excess"] = Figure(excess, brief.unit)
        figures["buffer"] = _ratio(excess + values["reserve"], values["senior"], "%")
        return ("excess = pool - senior", "buffer = (excess + reserve) / senior * 100")
    if brief.template == "acquisition":
        debt = values["price"] - values["equity"]
        if debt < 0:
            raise DataError("인수가격을 초과하는 출자금은 이 산식으로 계산할 수 없습니다.")
        figures["funding"] = Figure(debt, brief.unit)
        figures["multiple"] = _ratio(debt, values["ebitda"], "배")
        return ("funding = price - equity", "multiple = funding / ebitda")
    prior, current = values["prior_revenue"], values["revenue"]
    figures["growth"] = _ratio(current - prior, prior, "%")
    figures["margin"] = _ratio(values["operating_profit"], current, "%")
    return (
        "growth = (revenue - prior_revenue) / prior_revenue * 100",
        "margin = operating_profit / revenue * 100",
    )


def calculate(brief: Brief, book: Workbook) -> Calculation:
    """Compare stated amounts exactly and ratios at their declared output precision."""
    keys = _REQUIRED.get(brief.template)
    if keys is None:
        raise DataError("지원하는 template: " + ", ".join(_REQUIRED))
    if set(keys) != brief.inputs.keys():
        raise DataError("필수 입력 항목만 지정하세요: " + ", ".join(keys))
    figures = {key: convert(brief.inputs[key], book, brief.unit) for key in keys}
    for key, figure in figures.items():
        if key != "operating_profit" and figure.value < 0:
            raise DataError(f"{key}: 음수를 입력할 수 없습니다.")
        if len(figure.text.partition(".")[2]) > 6:
            raise DataError(f"{key}: 금액은 보고서 단위로 소수 여섯 자리까지 지원합니다.")
    with localcontext(PRECISION):
        checks = _derive(brief, figures)
    for key, figure in figures.items():
        if len(figure.text.replace(",", "").replace(".", "").lstrip("-")) > 30:
            raise DataError(f"{key}: 표시 자릿수가 30자리를 초과했습니다.")
    for key, item in brief.compare.items():
        if key not in figures:
            raise DataError(f"{key}: 대조할 지표가 없습니다.")
        if item == brief.inputs.get(key):
            raise DataError(f"{key}: 같은 입력을 대조 근거로 재사용할 수 없습니다.")
        figure = figures[key]
        if convert(item, book, figure.unit).shown != figure.shown:
            raise DataError(f"{key}: 원자료 대조값과 산출값이 다릅니다.")
    # The independent relation reader will also run at render and on tagged Word edits.
    terms = {key: figure.text for key, figure in figures.items()}
    if evaluate_checks(parse_checks(list(checks)), terms):
        raise DataError("재무 산식과 표시값이 일치하지 않습니다.")
    return Calculation(figures, checks, tuple(brief.compare))
