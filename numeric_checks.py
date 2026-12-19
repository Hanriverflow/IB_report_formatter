"""
Numeric consistency checks for term sheets: declared relations and schedules.

Values are read as displayed: Korean money units (`10억원`, `3,330만원`,
`5억 3,000만원`, `1,076,175,000원`), percentages (`4.78%`, `1.10%p`), basis
points and plain numbers (optionally `개월` or `년`). Brackets that mark
indicative figures (`[4.90]%`) and the words 약, 총, 내외, 수준 and 정도 are
ignored; thousands separators must group three digits. A comparison passes
within a tolerance: explicit, or by default half of the display step of the
stated value, so `12.66억원` agrees with any amount that rounds to it. The
checks only report disagreements; they never change a value and do not
establish financial correctness. Arithmetic uses exact decimals with ample
precision, and user input can never raise out of a check.

Changelog:
    - NEW: `checks:` relations between term values (`total = a + b * 2`).
    - NEW: Repayment schedule arithmetic for the table spec `schedule`.

Changelog (totals rows, hangeul-gosu review HD2):
    - NEW: `check_total_rows` compares each row a table spec lists in
      `total_rows` with the sum of the rows above it, for the runner's
      result only; it never rejects a document.
"""

import json
import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from decimal import Context, Decimal, DecimalException, localcontext
from typing import Any

# ═══════════════════════════════════════════════════════════════════════════════
# READING DISPLAYED VALUES
# ═══════════════════════════════════════════════════════════════════════════════

_MONEY_UNITS: dict[str, Decimal] = {
    "조": Decimal(10) ** 12,
    "억": Decimal(10) ** 8,
    "천만": Decimal(10) ** 7,
    "백만": Decimal(10) ** 6,
    "만": Decimal(10) ** 4,
    "천": Decimal(1000),
}
_SUFFIX_DIMENSIONS = {
    "%p": "percent",
    "%": "percent",
    "bps": "bp",
    "bp": "bp",
    "개월": "months",
    "년": "years",
}
# Thousands separators must group three digits (`1,234.5`, never `1,2` or `1,,000`).
_NUMBER = r"(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?"
_MONEY_PART_RE = re.compile(r"(" + _NUMBER + r")\s*(조|억|천만|백만|만|천)?\s*")
_SUFFIX_RE = re.compile(r"^(" + _NUMBER + r")\s*(%p|%|bps|bp|개월|년)?$", re.IGNORECASE)
_NOISE_RE = re.compile(r"[\[\]]|^\s*(?:약|총)\s*|\s*(?:내외|수준|정도)\s*$")
_NEGATIVE_PREFIXES = ("-", "−", "△", "▲")
_DASHES = frozenset("-‒–—―－")
_MAX_DIGITS = 30  # far beyond any amount in 원; keeps arithmetic exact
_CONTEXT = Context(prec=100)  # exact for sums and products of values with at most 30 digits


@dataclass(frozen=True)
class Quantity:
    """A value in its base unit (원, %, bp, months, years or plain) and its display step."""

    value: Decimal
    dimension: str
    step: Decimal = Decimal(0)


def _decimal(text: str) -> Decimal:
    digits = text.replace(",", "")
    if sum(character.isdigit() for character in digits) > _MAX_DIGITS:
        raise ValueError(f"{text!r} has more than {_MAX_DIGITS} digits")
    return Decimal(digits)


def _step(number: str) -> Decimal:
    """Smallest step a written number shows: `12.66` -> 0.01, `1,000` -> 1."""
    _, _, fraction = number.partition(".")
    return Decimal(1).scaleb(-len(fraction))


def read_quantity(text: str) -> Quantity:
    """Read a displayed amount, percentage or number.

    Args:
        text: Value as written, for example `[4.90]%`, `3,330만원` or `36개월`.

    Returns:
        The quantity; money is in 원.

    Raises:
        ValueError: The text is not a single readable value.
    """
    cleaned = text.strip()
    while True:
        stripped = _NOISE_RE.sub("", cleaned).strip()
        if stripped == cleaned:
            break
        cleaned = stripped
    negative = False
    if cleaned.startswith("(") and cleaned.endswith(")"):
        negative, cleaned = True, cleaned[1:-1].strip()
    if cleaned[:1] in _NEGATIVE_PREFIXES:
        negative, cleaned = True, cleaned[1:].strip()
    quantity = _read_money(cleaned) or _read_suffixed(cleaned)
    if quantity is None:
        raise ValueError(f"cannot read {text!r} as a number")
    if negative:
        return Quantity(-quantity.value, quantity.dimension, quantity.step)
    return quantity


def _read_money(text: str) -> Quantity | None:
    """Read `5억 3,000만원`-style money; None when the text is not money."""
    body = text[:-1].rstrip() if text.endswith("원") else text
    parts = list(_MONEY_PART_RE.finditer(body))
    if not parts or "".join(part.group(0) for part in parts) != body:
        return None
    units = [part.group(2) for part in parts]
    if not text.endswith("원") and not any(unit in ("조", "억", "만") for unit in units):
        return None
    if any(unit is None for unit in units[:-1]):
        return None  # only the last part may lack a unit (`5억 3,000만원`, not `5 3억원`)
    with localcontext(_CONTEXT):
        value = sum(
            (
                _decimal(part.group(1)) * _MONEY_UNITS.get(part.group(2) or "", Decimal(1))
                for part in parts
            ),
            Decimal(0),
        )
        last = parts[-1]
        step = _step(last.group(1)) * _MONEY_UNITS.get(last.group(2) or "", Decimal(1))
    return Quantity(value, "money", step)


def _read_suffixed(text: str) -> Quantity | None:
    match = _SUFFIX_RE.match(text)
    if match is None:
        return None
    suffix = (match.group(2) or "").lower()
    return Quantity(
        _decimal(match.group(1)), _SUFFIX_DIMENSIONS.get(suffix, "plain"), _step(match.group(1))
    )


def read_cell_number(text: str) -> tuple[Decimal, Decimal] | None:
    """Read a plain table number such as `1,234.5`, `(12)` or `△3`.

    Args:
        text: Visible cell text.

    Returns:
        (value, display step); a dash placeholder reads as zero. None for a
        blank or text without digits (such as `대출실행`), which states nothing.

    Raises:
        ValueError: The text has digits but is not one plain number.
    """
    cleaned = text.strip()
    if cleaned and set(cleaned) <= _DASHES:
        return Decimal(0), Decimal(1)
    if not any(char.isdigit() for char in cleaned):
        return None
    quantity = read_quantity(cleaned)
    if quantity.dimension != "plain":
        raise ValueError(f"cannot read {text!r} as a plain number")
    return quantity.value, quantity.step


def format_quantity(quantity: Quantity, *, exact: bool = False) -> str:
    """Display a quantity for a diagnostic message (money in 원 with separators)."""
    with localcontext(_CONTEXT):
        value = quantity.value
        if exact:
            value = value.normalize()
        elif value == value.to_integral():
            value = value.quantize(Decimal(1))
        else:
            value = value.quantize(Decimal("0.000001")).normalize()
        shown = format(value, ",f")
    suffix = {"money": "원", "percent": "%", "bp": "bp", "months": "개월", "years": "년"}
    return shown + suffix.get(quantity.dimension, "")


def money_unit(unit_text: str) -> Decimal | None:
    """The 원 multiplier of a table unit such as `억원`, `금액 백만원` or `원`."""
    match = re.search(r"(조|억|천만|백만|만|천)?원\s*$", unit_text.strip())
    if match is None:
        return None
    return _MONEY_UNITS.get(match.group(1) or "", Decimal(1))


# ═══════════════════════════════════════════════════════════════════════════════
# RELATIONS BETWEEN TERM VALUES (`checks:`)
# ═══════════════════════════════════════════════════════════════════════════════

# Custom document property holding the checks as JSON, for `docx-audit`.
CHECKS_PROPERTY = "ibrep.checks"

_TOKEN_RE = re.compile(
    r"\s*(?:(?P<number>\d+(?:\.\d+)?)|(?P<name>[a-z][a-z0-9_]*)|(?P<op>[-+*/()=]))"
)
_MAX_TOKENS = 200  # bounds parsing and evaluation depth
_MAX_NESTING = 20

Node = tuple[Any, ...]  # ("number", Decimal), ("name", key), ("negate", node) or (op, left, right)


class CheckError(ValueError):
    """A check that cannot be evaluated (undefined term, unreadable value, units)."""


@dataclass(frozen=True)
class Check:
    """One declared relation `left = right`, with an optional explicit tolerance."""

    source: str
    left: Node
    right: Node
    tolerance: str | None = None


def _tokens(source: str) -> list[tuple[str, str]]:
    tokens: list[tuple[str, str]] = []
    position = 0
    source = source.rstrip()
    while position < len(source):
        match = _TOKEN_RE.match(source, position)
        if match is None or match.end() == position:
            raise ValueError(f"checks: unexpected text in {source!r} at {source[position:]!r}")
        kind = match.lastgroup or ""
        tokens.append((kind, match.group(kind)))
        if len(tokens) > _MAX_TOKENS:
            raise ValueError(f"checks: a relation side may have at most {_MAX_TOKENS} parts")
        position = match.end()
    return tokens


class _Parser:
    """Recursive-descent parser for `+ - * /`, parentheses, numbers and term keys."""

    def __init__(self, source: str) -> None:
        self.source = source
        self.tokens = _tokens(source)
        self.index = 0
        self.depth = 0

    def peek(self) -> tuple[str, str]:
        return self.tokens[self.index] if self.index < len(self.tokens) else ("end", "")

    def take(self) -> tuple[str, str]:
        token = self.peek()
        self.index += 1
        return token

    def fail(self) -> ValueError:
        return ValueError(f"checks: cannot read {self.source!r}")

    def expression(self) -> Node:
        node = self.term()
        while self.peek() in (("op", "+"), ("op", "-")):
            node = (self.take()[1], node, self.term())
        return node

    def term(self) -> Node:
        node = self.factor()
        while self.peek() in (("op", "*"), ("op", "/")):
            node = (self.take()[1], node, self.factor())
        return node

    def factor(self) -> Node:
        kind, text = self.take()
        if kind == "number":
            return ("number", _decimal(text))
        if kind == "name":
            return ("name", text)
        if (kind, text) == ("op", "-"):
            return ("negate", self.factor())
        if (kind, text) == ("op", "("):
            self.depth += 1
            if self.depth > _MAX_NESTING:
                raise ValueError(f"checks: parentheses nest more than {_MAX_NESTING} deep")
            node = self.expression()
            if self.take() != ("op", ")"):
                raise self.fail()
            self.depth -= 1
            return node
        raise self.fail()


def parse_checks(raw: Any) -> list[Check]:
    """Validate the `checks:` frontmatter list.

    Args:
        raw: A list of `"left = right"` strings or `{check, tolerance}` mappings.

    Returns:
        The parsed checks.

    Raises:
        ValueError: The list, an item, an expression or a tolerance is malformed.
    """
    if not isinstance(raw, list):
        raise ValueError("checks must be a list of `left = right` relations")
    checks: list[Check] = []
    for item in raw:
        tolerance: str | None = None
        if isinstance(item, dict):
            if set(item) - {"check", "tolerance"} or "check" not in item:
                raise ValueError("checks: a mapping needs `check` and may have `tolerance`")
            source, raw_tolerance = item["check"], item.get("tolerance")
            if raw_tolerance is not None:
                if isinstance(raw_tolerance, bool) or not isinstance(
                    raw_tolerance, (str, int, float)
                ):
                    raise ValueError("checks: tolerance must be a value such as `0.01억원`")
                tolerance = str(raw_tolerance)
                read_quantity(tolerance)
        else:
            source = item
        if not isinstance(source, str) or source.count("=") != 1:
            raise ValueError("checks: each relation needs exactly one `=`")
        left_text, right_text = source.split("=")
        left, right = _parse_side(left_text, source), _parse_side(right_text, source)
        checks.append(Check(source.strip(), left, right, tolerance))
    return checks


def _parse_side(text: str, source: str) -> Node:
    parser = _Parser(text)
    if not parser.tokens:
        raise ValueError(f"checks: {source!r} has an empty side")
    node = parser.expression()
    if parser.peek()[0] != "end":
        raise parser.fail()
    return node


def _evaluate(node: Node, values: Mapping[str, str]) -> Quantity:
    kind = node[0]
    if kind == "number":
        return Quantity(node[1], "plain", Decimal(0))
    if kind == "name":
        name = node[1]
        if name not in values:
            raise CheckError(f"undefined term {{{{{name}}}}}")
        try:
            return read_quantity(values[name])
        except ValueError:
            raise CheckError(f"cannot read {{{{{name}}}}} = {values[name]!r} as a number") from None
    if kind == "negate":
        inner = _evaluate(node[1], values)
        return Quantity(-inner.value, inner.dimension, inner.step)
    left, right = _evaluate(node[1], values), _evaluate(node[2], values)
    if kind in "+-":
        if left.dimension != right.dimension:
            raise CheckError(f"cannot add {left.dimension} and {right.dimension}")
        value = left.value + right.value if kind == "+" else left.value - right.value
        return Quantity(value, left.dimension)
    if kind == "*":
        if "plain" not in (left.dimension, right.dimension):
            raise CheckError(f"cannot multiply {left.dimension} by {right.dimension}")
        dimension = right.dimension if left.dimension == "plain" else left.dimension
        return Quantity(left.value * right.value, dimension)
    if right.value == 0:
        raise CheckError("division by zero")
    if right.dimension == "plain":
        return Quantity(left.value / right.value, left.dimension)
    if right.dimension == left.dimension:
        return Quantity(left.value / right.value, "plain")
    raise CheckError(f"cannot divide {left.dimension} by {right.dimension}")


def evaluate_check(check: Check, values: Mapping[str, str]) -> str | None:
    """Evaluate one relation against term values.

    Args:
        check: Parsed relation.
        values: Term key -> value as displayed.

    Returns:
        None when both sides agree within the tolerance, else a diagnostic.
    """
    try:
        with localcontext(_CONTEXT):
            left, right = _evaluate(check.left, values), _evaluate(check.right, values)
            if left.dimension != right.dimension:
                raise CheckError(f"the sides are {left.dimension} and {right.dimension}")
            if check.tolerance is not None:
                tolerance = read_quantity(check.tolerance)
                if tolerance.dimension not in (left.dimension, "plain"):
                    raise CheckError(
                        f"the tolerance is {tolerance.dimension}, not {left.dimension}"
                    )
                allowed = abs(tolerance.value)
            else:
                allowed = left.step / 2
            difference = left.value - right.value
            if abs(difference) <= allowed:
                return None
            return (
                f"Check failed: {check.source} (left {format_quantity(left)}, "
                f"right {format_quantity(right)}, "
                f"difference {format_quantity(Quantity(difference, left.dimension))})"
            )
    except CheckError as error:
        return f"Check cannot be evaluated: {check.source} ({error})"
    except (DecimalException, ValueError) as error:
        return f"Check cannot be evaluated: {check.source} ({error or 'arithmetic error'})"


def evaluate_checks(checks: Sequence[Check], values: Mapping[str, str]) -> list[str]:
    """Diagnostics for every relation that fails or cannot be evaluated."""
    return [message for check in checks if (message := evaluate_check(check, values)) is not None]


def check_names(checks: Sequence[Check]) -> list[str]:
    """Term keys the checks refer to, in first-use order."""
    names: list[str] = []

    def visit(node: Node) -> None:
        if node[0] == "name":
            if node[1] not in names:
                names.append(node[1])
        elif node[0] != "number":
            for child in node[1:]:
                visit(child)

    for check in checks:
        visit(check.left)
        visit(check.right)
    return names


def checks_to_json(checks: Sequence[Check], values: Mapping[str, str]) -> str:
    """Serialize checks for the `ibrep.checks` document property.

    The generated values of every referenced term are stored too, so the
    checks can be evaluated after editing even for terms without a content
    control in the body.

    Args:
        checks: Parsed relations.
        values: Term values at generation.

    Returns:
        JSON with `checks` and `values`.
    """
    return json.dumps(
        {
            "checks": [{"check": check.source, "tolerance": check.tolerance} for check in checks],
            "values": {name: values[name] for name in check_names(checks) if name in values},
        },
        ensure_ascii=False,
    )


def checks_from_json(text: str) -> tuple[list[Check], dict[str, str]]:
    """Read checks and generated values stored by `checks_to_json`.

    Raises:
        ValueError: The property is not a valid check list.
    """
    data = json.loads(text)
    if not isinstance(data, dict) or not isinstance(data.get("values"), dict):
        raise ValueError("the stored checks are not a checks/values object")
    items = data.get("checks")
    checks = parse_checks(
        [
            {key: value for key, value in item.items() if value is not None}
            if isinstance(item, dict)
            else item
            for item in items
        ]
        if isinstance(items, list)
        else items
    )
    return checks, {str(key): str(value) for key, value in data["values"].items()}


# ═══════════════════════════════════════════════════════════════════════════════
# REPAYMENT SCHEDULES (table spec `schedule`)
# ═══════════════════════════════════════════════════════════════════════════════


@dataclass(frozen=True)
class ScheduleSpec:
    """Zero-based columns and optional stated figures of a repayment schedule.

    Amounts (principal, tolerance) are in table units; the average life is in years.
    """

    repayment: int
    balance: int
    months: int | None = None
    principal: Decimal | None = None
    principal_step: Decimal | None = None  # display step of the stated principal
    total: bool = False  # the last body row is a totals row, not a period
    average_life: Quantity | None = None
    tolerance: Decimal | None = None  # for amounts only


def check_schedule(rows: Sequence[Sequence[str]], spec: ScheduleSpec) -> list[str]:
    """Check a repayment schedule's arithmetic.

    Each stated balance must equal the previous balance less that period's
    repayment (the first period starts from the stated principal, or else from
    its own balance plus repayment); the last balance (printed, or carried
    forward over blank balances after the last printed one) must be zero, the
    repayments must add up to the principal, a totals row must show their sum,
    and a stated weighted average life (in years, from a months column) must
    agree; with no repayments it cannot be worked out, which is reported. A
    dash reads as zero; a blank or text without digits (such as a
    drawdown label) states nothing, so it is no repayment and no balance.
    Amount tolerances are half of the display step of the stated value unless
    `tolerance` is given; the average life uses half of its own display step.

    Args:
        rows: Visible text of each body row's cells, in table order.
        spec: Columns and stated figures.

    Returns:
        One diagnostic per disagreement (row numbers count body rows from 1).
    """
    try:
        with localcontext(_CONTEXT):
            return _check_schedule(rows, spec)
    except DecimalException as error:
        return [f"the schedule cannot be checked ({error or 'arithmetic error'})"]


def _check_schedule(rows: Sequence[Sequence[str]], spec: ScheduleSpec) -> list[str]:
    problems: list[str] = []
    periods = list(rows[:-1]) if spec.total and rows else list(rows)
    if not periods:
        return ["the schedule has no period rows"]

    def number(
        row_index: int,
        row: Sequence[str],
        column: int | None,
        what: str,
    ) -> tuple[Decimal, Decimal] | None:
        if column is None or column >= len(row):
            return None
        try:
            return read_cell_number(row[column])
        except ValueError:
            problems.append(f"row {row_index + 1}: cannot read the {what} {row[column]!r}")
            return None

    def allowed(step: Decimal) -> Decimal:
        return spec.tolerance if spec.tolerance is not None else step / 2

    repayments: list[tuple[Decimal, Decimal | None]] = []
    previous: Decimal | None = spec.principal
    opening: Decimal | None = spec.principal
    opening_step: Decimal = spec.principal_step if spec.principal_step is not None else Decimal(1)
    last_balance: tuple[Decimal, Decimal] | None = None
    carried = False  # the last row states no balance
    for index, row in enumerate(periods):
        repaid = number(index, row, spec.repayment, "repayment")
        balance = number(index, row, spec.balance, "balance")
        months = number(index, row, spec.months, "months")
        amount = repaid[0] if repaid else Decimal(0)
        repayments.append((amount, months[0] if months else None))
        carried = balance is None
        if balance is None:  # nothing stated: carry the expected balance forward
            previous = previous - amount if previous is not None else None
            continue
        if previous is None:
            opening, opening_step = balance[0] + amount, balance[1]
        elif abs(previous - amount - balance[0]) > allowed(balance[1]):
            expected = previous - amount
            problems.append(
                f"row {index + 1}: balance {_plain(balance[0])} should be "
                f"{_plain(previous)} − {_plain(amount)} = {_plain(expected)}"
            )
        previous = balance[0]
        last_balance = balance
    repaid_total = sum((amount for amount, _ in repayments), Decimal(0))
    unreconciled = opening is not None and abs(repaid_total - opening) > allowed(opening_step)
    # The balance after the last row: the printed one, or, when the last rows
    # leave it blank, the expected balance carried forward from the last
    # printed one (judged with that printed balance's display step). A
    # carried balance is the principal less the repayments, so when the
    # repayments do not add up to the principal it only restates that
    # message (an unmarked totals row, for one) and is not reported twice.
    if (
        last_balance is not None
        and previous is not None
        and abs(previous) > allowed(last_balance[1])
        and not (carried and unreconciled)
    ):
        problems.append(f"the last balance is {_plain(previous)}, not 0")
    if unreconciled and opening is not None:
        problems.append(
            f"repayments add up to {_plain(repaid_total)}, not the principal {_plain(opening)}"
        )
    if spec.total and rows:
        stated = number(len(rows) - 1, rows[-1], spec.repayment, "total repayment")
        if stated is None:
            problems.append("the totals row shows no repayment total")
        elif abs(stated[0] - repaid_total) > allowed(stated[1]):
            problems.append(
                f"the totals row shows {_plain(stated[0])}, "
                f"but the repayments add up to {_plain(repaid_total)}"
            )
    if spec.average_life is not None:
        if spec.months is None:
            problems.append("average_life needs the months column")
        elif not repaid_total:
            # No weights: a stated figure the check cannot establish must not
            # pass as checked.
            problems.append(
                "the weighted average life cannot be worked out: the repayments add up to 0"
            )
        else:
            if any(months is None for amount, months in repayments if amount):
                problems.append("average_life needs the months of every repayment")
            else:
                weighted = sum(
                    (amount * (months or 0) for amount, months in repayments), Decimal(0)
                )
                years = weighted / repaid_total / 12
                stated_life = spec.average_life
                if abs(years - stated_life.value) > stated_life.step / 2:
                    computed = Quantity(years.quantize(Decimal("0.001")), "years")
                    problems.append(
                        f"the weighted average life is {format_quantity(computed)}, "
                        f"not the stated {format_quantity(stated_life)}"
                    )
    return problems


def _plain(value: Decimal) -> str:
    return format_quantity(Quantity(value, "plain"))


# ═══════════════════════════════════════════════════════════════════════════════
# TOTALS ROWS (table spec `total_rows`)
# ═══════════════════════════════════════════════════════════════════════════════

# Column roles whose cells are not amounts to add: labels, dates and ratios.
_UNADDED_ROLES = frozenset({"text", "code", "date", "percent", "bps", "multiple"})
# A ratio is not added, whatever its column (`8.3%`, `25bp`).
_RATIO_DIMENSIONS = frozenset({"percent", "bp"})
_CURRENCY_PREFIX = re.compile(r"^([(\-−△▲]?)\s*(KRW|₩|USD|US\$|\$)\s*", re.IGNORECASE)


def check_total_rows(
    rows: Sequence[Sequence[str | None]],
    total_rows: Sequence[int],
    subtotal_rows: Sequence[int] = (),
    roles: Sequence[str] = (),
    *,
    total_tolerance: str | Decimal | None = None,
) -> tuple[list[dict[str, Any]], int]:
    """Compare each listed totals row with the sum of the rows above it.

    Only rows the table spec lists in `total_rows` are checked (owner decision
    HD2, 2026-12-09); nothing is read from a label such as `합계`. A totals
    row's range is the body rows after the totals row before it (or from the
    first body row). In each column where the totals row states an amount,
    that amount is compared with the sum of the range's rows that are not
    subtotal rows; when none of them states an amount in that column, with the
    sum of the range's subtotal rows. A blank cell, a dash, text without
    digits and a merged cell state nothing. A column whose spec role is a
    label, a date or a ratio (`text`, `code`, `date`, `percent`, `bps`,
    `multiple`) and a cell written as a ratio (`8.3%`, `25bp`) are not added.
    A declared money column defaults to rounded. Other columns retain the
    legacy allowance of the coarsest display step for every number added.

    Args:
        rows: Visible text of each body row's cells, in table order; None for
            a merged cell.
        total_rows: One-based body rows listed as totals rows.
        subtotal_rows: One-based body rows listed as subtotal rows.
        roles: The spec's column roles, when it gives them.
        total_tolerance: `legacy`, `exact` (zero), `rounded` (half the sum of all steps,
            including the total), `truncated` (toward zero, exclusive bounds)
            or an absolute Decimal in base units (원, USD or written numbers).

    Returns:
        The findings and the number of total cells compared. A finding has
        `kind`, `row` and `column` (one-based; None for the whole row) and:
        `mismatch` gives `stated`, `sum`, `difference`, `tolerance`, the
        `rows` added and whether they were `subtotals`; `unreadable` gives
        the `text` of the cell `at_row` that cannot be added and the
        `reason`; `not_a_sum` gives the `reason` the row cannot be a sum.
    """
    with localcontext(_CONTEXT):
        return _check_total_rows(
            rows, sorted(set(total_rows)), set(subtotal_rows), roles, total_tolerance
        )


def _check_total_rows(
    rows: Sequence[Sequence[str | None]],
    total_rows: Sequence[int],
    subtotal_rows: set[int],
    roles: Sequence[str],
    total_tolerance: str | Decimal | None,
) -> tuple[list[dict[str, Any]], int]:
    findings: list[dict[str, Any]] = []
    checked = 0
    start = 1
    for total in total_rows:
        if not 1 <= total <= len(rows):
            continue  # a row the table does not have (a model built by hand)
        body = range(start, total)  # the rows after the totals row before it
        start = total + 1
        stated: list[tuple[int, Quantity]] = []
        before = len(findings)
        for column, text in enumerate(rows[total - 1]):
            role = roles[column] if column < len(roles) else ""
            if role in _UNADDED_ROLES:
                continue
            try:
                quantity = _stated_amount(text)
            except ValueError:
                if role in ("money", "number"):
                    findings.append(_unreadable(total, column, total, text, "not one number"))
                continue  # a label with digits (`합계 (3건)`), not an amount
            if quantity is None:
                continue
            if quantity.dimension in _RATIO_DIMENSIONS:
                if role in ("money", "number"):
                    findings.append(
                        _unreadable(total, column, total, text, "ratio in amount column")
                    )
            else:
                stated.append((column, quantity))
        if not stated:
            if len(findings) == before:
                findings.append(_not_a_sum(total, "the row states no amount"))
            continue
        if not body:
            findings.append(
                _not_a_sum(total, "no row stands between it and the totals row or table start")
            )
            continue
        listed = len(findings)
        compared = 0
        for column, quantity in stated:
            role = roles[column] if column < len(roles) else ""
            policy = total_tolerance
            if policy is None and role == "money":
                policy = "rounded"
            finding, was_compared = _compare_total(
                rows, body, subtotal_rows, total, column, quantity, policy
            )
            compared += was_compared
            if finding is not None:
                findings.append(finding)
            elif not was_compared and role in ("money", "number"):
                findings.append(
                    _unreadable(
                        total, column, total, rows[total - 1][column], "no amounts above total"
                    )
                )
        checked += compared
        if not compared and len(findings) == listed:
            findings.append(_not_a_sum(total, "no row above it states an amount in its columns"))
    return findings, checked


def _compare_total(
    rows: Sequence[Sequence[str | None]],
    body: range,
    subtotal_rows: set[int],
    total: int,
    column: int,
    stated: Quantity,
    policy: str | Decimal | None,
) -> tuple[dict[str, Any] | None, bool]:
    """Compare one total cell with the sum of its column.

    Returns:
        A finding (or None) and whether the cell was compared with a sum.
    """

    def show(amount: Decimal) -> str:
        shown = format_quantity(Quantity(amount, stated.dimension), exact=True)
        return "USD " + shown if stated.dimension == "usd" else shown

    details = [row for row in body if row not in subtotal_rows]
    subtotals = [row for row in body if row in subtotal_rows]
    for candidates, from_subtotals in ((details, False), (subtotals, True)):
        added: list[int] = []
        value = Decimal(0)
        step = stated.step
        steps = stated.step
        # For truncation the total's error enters with the opposite sign.
        upward = stated.step if stated.value <= 0 else Decimal(0)
        downward = stated.step if stated.value >= 0 else Decimal(0)
        for row in candidates:
            cells = rows[row - 1]
            text = cells[column] if column < len(cells) else None
            try:
                quantity = _stated_amount(text)
            except ValueError:
                return _unreadable(total, column, row, text, "not one number"), False
            if quantity is None:
                continue
            if quantity.dimension != stated.dimension:
                return _unreadable(total, column, row, text, "not in the unit of the total"), False
            value += quantity.value
            step = max(step, quantity.step)
            if policy == "rounded":
                steps += quantity.step
            elif policy == "truncated":
                if quantity.value >= 0:
                    upward += quantity.step
                if quantity.value <= 0:
                    downward += quantity.step
            added.append(row)
        if not added:
            continue  # no amount in these rows: try the subtotal rows
        difference = stated.value - value
        if policy is None or policy == "legacy":
            tolerance = step * len(added)
        elif policy == "exact":
            tolerance = Decimal(0)
        elif policy == "rounded":
            tolerance = steps / 2
        elif policy == "truncated":
            tolerance = upward if difference > 0 else downward
        elif isinstance(policy, Decimal) and policy.is_finite() and policy >= 0:
            tolerance = policy
        else:
            raise ValueError("Invalid total_tolerance")
        if (
            not difference
            or abs(difference) < tolerance
            or (policy != "truncated" and abs(difference) == tolerance)
        ):
            return None, True
        return {
            "kind": "mismatch",
            "row": total,
            "column": column + 1,
            "stated": show(stated.value),
            "sum": show(value),
            "difference": show(difference),
            "tolerance": show(tolerance),
            "rows": added,
            "subtotals": from_subtotals,
        }, True
    return None, False


def _stated_amount(text: str | None) -> Quantity | None:
    """The amount a cell states, or None for a blank, a dash or text without digits.

    Raises:
        ValueError: The text has digits but is not one readable value.
    """
    cleaned = (text or "").strip()
    if not cleaned or set(cleaned) <= _DASHES or not any(char.isdigit() for char in cleaned):
        return None
    # Prefixes apply only to declared totals checks. $ means USD. Bare
    # numbers remain plain; neither headers nor neighbouring cells imply FX.
    prefix = _CURRENCY_PREFIX.match(cleaned)
    if prefix:
        sign, currency = prefix.groups()
        dimension = "money" if currency.upper() in ("KRW", "₩") else "usd"
        amount = read_quantity(sign + cleaned[prefix.end() :])
        if amount.dimension not in ("plain", dimension):
            raise ValueError("incompatible currency and unit")
        return Quantity(amount.value, dimension, amount.step)
    return read_quantity(cleaned)


def _not_a_sum(row: int, reason: str) -> dict[str, Any]:
    return {"kind": "not_a_sum", "row": row, "column": None, "reason": reason}


def _unreadable(total: int, column: int, row: int, text: str | None, reason: str) -> dict[str, Any]:
    return {
        "kind": "unreadable",
        "row": total,
        "column": column + 1,
        "at_row": row,
        "text": text,
        "reason": reason,
    }
