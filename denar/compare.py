"""Сравнение себестоимости блюда между двумя источниками цен (diff).

API:
    compare_sources(program, source_a, source_b, dish=None) -> DiffResult

Правила:

* ``source_a`` / ``source_b`` — id объявленных ``source``; одинаковые id —
  ``DenarEvalError`` («сравнивать источник с самим собой нельзя»);
* каждый источник оценивается отдельно: ``evaluate(..., raise_on_check=False)``,
  поэтому нехватка цены — ``DenarSourceError`` (как в ``evaluate``), а ложный
  ``check`` не роняет сравнение — он виден в ``checks_a`` / ``checks_b``
  (``CheckResult(ok=False)``);
* ``delta = b - a`` (новое минус старое), знак сохраняется: ``+0,30`` / ``-1,20``;
* позиция ``changed``, если изменилась цена или стоимость (``delta != 0``).

Единицы цены позиции в обоих источниках совпадают: ``evaluate`` уже проверил
``price.unit == norm.unit`` для каждого источника отдельно.
"""

from __future__ import annotations

from dataclasses import dataclass

from .evaluator import evaluate
from .money import DenarTypeError, Money
from .parser import Program
from .provenance import CheckResult, DenarEvalError
from .units import Qty, Rate

__all__ = [
    "DiffResult",
    "ItemDiff",
    "compare_sources",
]


@dataclass(frozen=True)
class ItemDiff:
    """Разница по одной позиции: ``a`` -> ``b``, ``delta = b - a``."""

    item: str
    price_a: Rate
    price_b: Rate
    delta_price: Money
    cost_a: Money
    cost_b: Money
    delta_cost: Money
    changed: bool


@dataclass(frozen=True)
class DiffResult:
    """Результат сравнения блюда между двумя источниками цен.

    ``yield_qty`` — выход блюда (отчёту нужен для строки «Партия (10 portion)»).
    ``checks_a`` / ``checks_b`` — проверки каждого источника отдельно: ложный
    ``check`` не бросает исключение, а виден здесь как ``CheckResult(ok=False)``.
    """

    dish: str
    source_a: str
    source_b: str
    items: list[ItemDiff]
    total_a: Money
    total_b: Money
    delta_total_per_portion: Money
    delta_total_batch: Money
    batch_a: Money
    batch_b: Money
    checks_a: list[CheckResult]
    checks_b: list[CheckResult]
    changed_count: int
    unchanged_count: int
    yield_qty: Qty


def compare_sources(
    program: Program,
    source_a: str,
    source_b: str,
    dish: str | None = None,
) -> DiffResult:
    """Сравнивает себестоимость блюда ``dish`` в источниках ``source_a`` -> ``source_b``."""
    if not isinstance(program, Program):
        raise DenarTypeError(
            f"compare_sources ожидает Program, получено "
            f"{type(program).__name__}: {program!r}"
        )
    if not isinstance(source_a, str):
        raise DenarTypeError(
            f"compare_sources: source_a должно быть str, получено "
            f"{type(source_a).__name__}: {source_a!r}"
        )
    if not isinstance(source_b, str):
        raise DenarTypeError(
            f"compare_sources: source_b должно быть str, получено "
            f"{type(source_b).__name__}: {source_b!r}"
        )
    if dish is not None and not isinstance(dish, str):
        raise DenarTypeError(
            f"compare_sources: dish должно быть str или None, получено "
            f"{type(dish).__name__}: {dish!r}"
        )
    if source_a == source_b:
        raise DenarEvalError(
            f"нельзя сравнивать source {source_a!r} с самим собой"
        )

    result_a = evaluate(program, source=source_a, dish=dish, raise_on_check=False)
    result_b = evaluate(program, source=source_b, dish=dish, raise_on_check=False)

    items: list[ItemDiff] = []
    for item_a, item_b in zip(result_a.items, result_b.items):
        delta_price = item_b.price.money - item_a.price.money
        delta_cost = item_b.cost - item_a.cost
        items.append(
            ItemDiff(
                item=item_a.item,
                price_a=item_a.price,
                price_b=item_b.price,
                delta_price=delta_price,
                cost_a=item_a.cost,
                cost_b=item_b.cost,
                delta_cost=delta_cost,
                changed=delta_price.kopecks != 0 or delta_cost.kopecks != 0,
            )
        )

    changed_count = sum(1 for item in items if item.changed)
    return DiffResult(
        dish=result_a.dish,
        source_a=source_a,
        source_b=source_b,
        items=items,
        total_a=result_a.cost_per_portion,
        total_b=result_b.cost_per_portion,
        delta_total_per_portion=result_b.cost_per_portion
        - result_a.cost_per_portion,
        delta_total_batch=result_b.cost_batch - result_a.cost_batch,
        batch_a=result_a.cost_batch,
        batch_b=result_b.cost_batch,
        checks_a=result_a.checks,
        checks_b=result_b.checks,
        changed_count=changed_count,
        unchanged_count=len(items) - changed_count,
        yield_qty=result_a.yield_qty,
    )
