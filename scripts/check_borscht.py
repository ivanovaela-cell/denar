"""Временный скрипт проверки примера examples/borscht.den (без парсера).

Парсер и evaluator ещё не реализованы, поэтому цены/нормы/yield захардкожены
1:1 с examples/borscht.den, а расчёт выполняется напрямую через Money.
"""

from __future__ import annotations

import sys
from decimal import Decimal
from pathlib import Path

# Позволяет запускать скрипт как `python scripts/check_borscht.py` из корня проекта.
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from denar.money import Money  # noqa: E402

YIELD_PORTIONS = Decimal("10")

# (item, unit, цена market, норма на порцию)
ITEMS: list[tuple[str, str, str, str]] = [
    ("beef", "kg", "520,00", "0,150"),
    ("potato", "kg", "35,00", "0,200"),
    ("beetroot", "kg", "28,00", "0,150"),
    ("cabbage", "kg", "30,00", "0,100"),
    ("carrot", "kg", "32,00", "0,050"),
    ("onion", "kg", "40,00", "0,050"),
    ("tomato_paste", "kg", "380,00", "0,030"),
    ("oil", "l", "180,00", "0,010"),
    ("salt", "kg", "15,00", "0,005"),
    ("water", "l", "5,00", "0,300"),
    ("flour", "kg", "45,90", "0,050"),
]

# Переопределения цен для источников (как в examples/borscht.den)
SOURCE_OVERRIDES: dict[str, dict[str, str]] = {
    "market": {},
    "market2": {"flour": "52,00"},
}


def decimal_from_den(text: str) -> Decimal:
    return Decimal(text.replace(",", "."))


def check_source(source: str) -> Money:
    print(f"=== source = {source} ===")
    print(f"{'item':<13} {'price':>8} {'× norm':>10} {'unit':<5} {'= Money':>10}")
    total = Money(0)
    for item, unit, market_price, norm in ITEMS:
        price = SOURCE_OVERRIDES[source].get(item, market_price)
        line = Money.parse(price) * decimal_from_den(norm)
        total = total + line
        print(f"{item:<13} {price:>8} {('× ' + norm):>10} {unit:<5} {str(line):>10}")
    batch = total * YIELD_PORTIONS
    print("-" * 52)
    print(f"Итого на порцию: {total}")
    print(f"Партия (yield {YIELD_PORTIONS} portion): {batch}")
    print()
    return total


def main() -> None:
    totals = {source: check_source(source) for source in SOURCE_OVERRIDES}
    diff = totals["market2"] - totals["market"]
    sign = "+" if diff.kopecks >= 0 else "-"
    print(
        f"Изменение market -> market2: {sign}{abs(diff)} на порцию "
        f"({sign}{abs(diff) * YIELD_PORTIONS} на партию)"
    )


if __name__ == "__main__":
    main()
