"""Exact unit conversion and display rules shared by the IB templates."""

from dataclasses import dataclass
from decimal import ROUND_HALF_UP, Context, Decimal, localcontext
from typing import Final

from data_excel import Workbook
from data_spec import KRW_UNITS, Cell, DataError, Evidence
from numeric_checks import money_unit

PRECISION: Final = Context(prec=120, rounding=ROUND_HALF_UP)
_RATIO_PLACES: Final = {"%": 1, "배": 2}


@dataclass(frozen=True, slots=True)
class Figure:
    """Unrounded value in the stated report unit, rounded only at presentation."""

    value: Decimal
    unit: str

    @property
    def shown(self) -> Decimal:
        places = _RATIO_PLACES.get(self.unit)
        with localcontext(PRECISION):
            if places is None:
                return self.value.normalize() if self.value else Decimal(0)
            result = self.value.quantize(Decimal(1).scaleb(-places))
            return result if result else result.copy_abs()

    @property
    def text(self) -> str:
        return format(self.shown, ",f")

    @property
    def label(self) -> str:
        return ("USD " + self.text) if self.unit == "USD" else self.text + self.unit

    @property
    def chart_number(self) -> float:
        number = float(self.shown)
        if Decimal(str(number)) != self.shown:
            raise DataError("차트에 정확히 표시할 수 없습니다. 보고서 단위를 조정하세요.")
        return number


def original(item: Evidence, book: Workbook) -> Decimal:
    origin = item.origin
    return book.values[origin] if isinstance(origin, Cell) else origin.value


def convert(item: Evidence, book: Workbook, unit: str) -> Figure:
    """Convert explicitly declared units only; never infer a currency or percentage."""
    value = original(item, book)
    with localcontext(PRECISION):
        if unit == item.unit:
            return Figure(value, unit)
        if unit == "%" and item.unit == "fraction":
            return Figure(value * 100, unit)
        if unit in KRW_UNITS and item.unit in KRW_UNITS:
            source = money_unit(item.unit)
            target = money_unit(unit)
            if source is not None and target is not None:
                return Figure(value * source / target, unit)
    raise DataError("금액·통화 또는 비율 단위가 다릅니다. 환율과 백분율은 추정하지 않습니다.")
