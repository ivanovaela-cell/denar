"""Провенанс вычислений Denar: результаты оценки, ошибки и шаги ``trace``.

Модуль не выполняет расчётов — хранит результат и формирует читаемые строки
``trace``:

* ``ItemCost`` — статья расчёта: ``price × norm = cost`` из конкретного ``source``;
* ``CheckResult`` — результат проверки ``check``;
* ``EvaluationResult`` — итог оценки блюда (порция, партия, статьи, ``trace``, checks);
* ``DenarEvalError`` и наследники — ошибки вычисления с номером строки;
* ``trace_item`` / ``trace_total`` / ``trace_round`` / ``trace_check`` /
  ``trace_batch`` — сборка шагов ``trace``.

``Source`` (AST-узел ``source``: ``id``, ``title``, ``date``, ``line``) живёт в
``denar.parser`` и здесь не дублируется.
"""

from __future__ import annotations

from dataclasses import dataclass

from .money import Money
from .units import DenarUnitError, Qty, Rate

__all__ = [
    "CheckResult",
    "DenarCheckError",
    "DenarEvalError",
    "DenarNormError",
    "DenarSourceError",
    "DenarUnitMismatchError",
    "DenarYieldError",
    "EvaluationResult",
    "ItemCost",
    "trace_batch",
    "trace_check",
    "trace_item",
    "trace_round",
    "trace_total",
]


# --- ошибки вычисления -----------------------------------------------------


class DenarEvalError(ValueError):
    """Ошибка вычисления Denar с необязательным номером строки."""

    def __init__(self, message: str, *, line: int | None = None) -> None:
        self.message = message
        self.line = line
        text = message if line is None else f"Строка {line}: {message}"
        super().__init__(text)


class DenarSourceError(DenarEvalError):
    """Для ``item`` из ``rule`` нет цены в выбранном ``source`` (отката нет)."""

    def __init__(
        self,
        message: str,
        *,
        line: int | None = None,
        item: str | None = None,
        source_id: str | None = None,
        dish: str | None = None,
    ) -> None:
        super().__init__(message, line=line)
        self.item = item
        self.source_id = source_id
        self.dish = dish


class DenarNormError(DenarEvalError):
    """Нет ``norm`` для ``item`` из ``rule`` (или ``norm`` лишний)."""

    def __init__(
        self,
        message: str,
        *,
        line: int | None = None,
        item: str | None = None,
        dish: str | None = None,
    ) -> None:
        super().__init__(message, line=line)
        self.item = item
        self.dish = dish


class DenarYieldError(DenarEvalError):
    """У блюда нет ``yield``."""

    def __init__(
        self, message: str, *, line: int | None = None, dish: str | None = None
    ) -> None:
        super().__init__(message, line=line)
        self.dish = dish


class DenarUnitMismatchError(DenarEvalError, DenarUnitError):
    """Единица ``price`` не совпадает с единицей ``norm``.

    Наследует и ``DenarEvalError`` (с ``line``), и ``DenarUnitError`` —
    ловится любым из них.
    """

    def __init__(
        self,
        message: str,
        *,
        line: int | None = None,
        item: str | None = None,
        price_unit: object = None,
        norm_unit: object = None,
        price_line: int | None = None,
        norm_line: int | None = None,
    ) -> None:
        super().__init__(message, line=line)
        self.item = item
        self.price_unit = price_unit
        self.norm_unit = norm_unit
        self.price_line = price_line
        self.norm_line = norm_line


class DenarCheckError(DenarEvalError):
    """Условие ``check`` ложно."""

    def __init__(
        self,
        message: str,
        *,
        line: int | None = None,
        dish: str | None = None,
        op: str | None = None,
        actual: Money | None = None,
        expected: Money | None = None,
        user_message: str | None = None,
    ) -> None:
        super().__init__(message, line=line)
        self.dish = dish
        self.op = op
        self.actual = actual
        self.expected = expected
        self.user_message = user_message


# --- результат оценки -------------------------------------------------------


@dataclass(frozen=True)
class ItemCost:
    """Стоимость одного ``item`` в расчёте: ``price × norm = cost``."""

    item: str
    price: Rate
    norm: Qty
    cost: Money
    source_id: str


@dataclass(frozen=True)
class CheckResult:
    """Результат проверки ``check`` (в ``EvaluationResult.checks`` — успешные)."""

    dish: str
    op: str
    expected: Money
    actual: Money
    ok: bool
    message: str | None = None
    line: int = 0
    text: str = ""


@dataclass
class EvaluationResult:
    """Результат оценки блюда.

    ``source_id`` — явно выбранный источник (``evaluate(..., source=...)``)
    либо ``None``, если цены брались по правилу «первая объявленная»;
    фактический источник каждого ``item`` — в ``items[i].source_id`` и ``trace``.
    """

    dish: str
    cost_per_portion: Money
    cost_batch: Money
    yield_qty: Qty
    items: list[ItemCost]
    trace: list[str]
    checks: list[CheckResult]
    source_id: str | None


# --- шаги trace -------------------------------------------------------------


def trace_item(
    item: str, price: Rate, norm: Qty, cost: Money, source_id: str | None
) -> str:
    """Шаг по статье: ``item: price × norm = cost (source: id)``."""
    return f"{item}: {price} × {norm} = {cost} (source: {source_id})"


def trace_total(cost: Money) -> str:
    """Шаг с итогом на порцию."""
    return f"Итого на порцию: {cost}"


def trace_round(dish: str, digits: int, before: Money, after: Money) -> str:
    """Шаг явного округления ``round``."""
    return f"round {dish} {digits}: {before} → {after}"


def trace_check(
    dish: str, op: str, actual: Money, expected: Money, ok: bool = True
) -> str:
    """Шаг проверки ``check``."""
    verdict = "выполнено" if ok else "не выполнено"
    return f"check {dish} {op} {expected}: {actual} {op} {expected} — {verdict}"


def trace_batch(
    cost_per_portion: Money, yield_qty: Qty, cost_batch: Money
) -> str:
    """Шаг расчёта партии: ``cost_per_portion × yield = cost_batch``."""
    return f"Партия: {cost_per_portion} × {yield_qty} = {cost_batch}"
