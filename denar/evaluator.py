"""Вычисление .den-программы: себестоимость порции и партии.

API:
    evaluate(program, source=None, dish=None, *, raise_on_check=True)
        -> EvaluationResult

Порядок работы:

1. Валидация до расчёта (без частичных вычислений):
   * у каждого ``item`` из ``rule`` есть ``norm`` этого блюда (иначе
     ``DenarNormError`` со строкой ``rule``); лишние ``norm`` блюда, не
     перечисленные в ``rule``, — тоже ошибка (строка ``norm``);
   * у каждого ``item`` есть ``price`` в выбранном ``source`` (или первая
     объявленная цена при ``source=None``); иначе ``DenarSourceError`` со
     строкой ``rule`` и именем ``item``/``source`` — тихого отката нет;
   * единица ``price`` совпадает с единицей ``norm`` (иначе
     ``DenarUnitMismatchError`` с обеими единицами и номером строки ``norm``);
   * ``yield`` блюда существует и выражен в ``portion`` (``require_portion``).
2. Расчёт:
   * ``item_cost = price × norm`` (``Rate * Qty -> Money``, half-up до копейки);
   * ``cost_per_portion = Σ item_cost`` (в копейках, точно);
   * явный ``round`` округляет ``cost_per_portion`` half-up до ``digits``
     знаков (0 — рубли, 1 — 10 копеек, 2 — копейка) и пишет шаг в ``trace``;
   * каждый ``check`` сравнивает ``cost_per_portion`` после ``round`` с
     ``money``; ложное условие — ``DenarCheckError`` с сообщением пользователя
     (или автосообщением), истинное — ``CheckResult(ok=True)`` и шаг в ``trace``.
     При ``raise_on_check=False`` ложное условие не бросает исключение, а
     записывается как ``CheckResult(ok=False)`` и шаг ``trace`` «не выполнено»
     (нужно сравнению источников — ``denar.compare``);
   * ``cost_batch = cost_per_portion × yield.value`` (``Money * scalar``).
3. ``trace``: шаг на каждый ``item``, итог, ``round`` (если есть), ``check``,
   партия.

Если в программе несколько ``rule``, блюдо нужно выбрать параметром ``dish``.
"""

from __future__ import annotations

from decimal import ROUND_HALF_UP, Decimal

from .money import DenarTypeError, Money
from .parser import Check, Norm, Price, Program, Rule, Yield
from .provenance import (
    CheckResult,
    DenarCheckError,
    DenarEvalError,
    DenarNormError,
    DenarSourceError,
    DenarUnitMismatchError,
    DenarYieldError,
    EvaluationResult,
    ItemCost,
    trace_batch,
    trace_check,
    trace_item,
    trace_round,
    trace_total,
)
from .units import Qty, Rate, require_portion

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
    "evaluate",
]

_CHECK_FUNCS = {
    "<": lambda a, b: a < b,
    "<=": lambda a, b: a <= b,
    ">": lambda a, b: a > b,
    ">=": lambda a, b: a >= b,
    "==": lambda a, b: a == b,
    "!=": lambda a, b: a != b,
}


def _round_money(money: Money, digits: int) -> Money:
    """Явное округление ``Money`` half-up до ``digits`` знаков после запятой.

    ``digits``: 0 — до рублей (100 копеек), 1 — до 10 копеек, 2 — до копейки.
    """
    if isinstance(digits, bool) or not isinstance(digits, int) or not 0 <= digits <= 2:
        raise DenarEvalError(
            f"round: число знаков должно быть целым 0..2, получено {digits!r}"
        )
    step = 10 ** (2 - digits)
    if step == 1:
        return money
    units = (Decimal(abs(money.kopecks)) / Decimal(step)).to_integral_value(
        rounding=ROUND_HALF_UP
    )
    rounded = int(units) * step
    if money.kopecks < 0:
        rounded = -rounded
    return Money(rounded)


def _select_rule(program: Program, dish: str | None) -> Rule:
    if dish is None:
        if not program.rules:
            raise DenarEvalError("в программе нет ни одного rule")
        if len(program.rules) > 1:
            names = ", ".join(rule.dish for rule in program.rules)
            raise DenarEvalError(
                f"в программе несколько rule ({names}): укажите dish"
            )
        return program.rules[0]
    for rule in program.rules:
        if rule.dish == dish:
            return rule
    raise DenarEvalError(f"rule для блюда {dish!r} не найден")


def _find_yield(program: Program, rule: Rule) -> Yield:
    for yld in program.yields:
        if yld.dish == rule.dish:
            return yld
    raise DenarYieldError(
        f"для блюда {rule.dish!r} нет yield", line=rule.line, dish=rule.dish
    )


def evaluate(
    program: Program,
    source: str | None = None,
    dish: str | None = None,
    *,
    raise_on_check: bool = True,
) -> EvaluationResult:
    """Вычисляет себестоимость порции и партии блюда ``dish`` (см. модуль).

    ``raise_on_check=False`` — ложный ``check`` не бросает ``DenarCheckError``,
    а попадает в ``result.checks`` как ``CheckResult(ok=False)`` (нужно
    ``denar.compare``, чтобы сравнение показывало «check перестал проходить»).
    """
    if not isinstance(program, Program):
        raise DenarTypeError(
            f"evaluate ожидает Program, получено {type(program).__name__}: {program!r}"
        )
    if source is not None and not isinstance(source, str):
        raise DenarTypeError(
            f"evaluate: source должно быть str или None, получено "
            f"{type(source).__name__}: {source!r}"
        )
    if dish is not None and not isinstance(dish, str):
        raise DenarTypeError(
            f"evaluate: dish должно быть str или None, получено "
            f"{type(dish).__name__}: {dish!r}"
        )
    if not isinstance(raise_on_check, bool):
        raise DenarTypeError(
            f"evaluate: raise_on_check должно быть bool, получено "
            f"{type(raise_on_check).__name__}: {raise_on_check!r}"
        )

    rule = _select_rule(program, dish)
    dish_name = rule.dish

    # --- валидация до расчёта ---------------------------------------------
    if source is not None and source not in program.sources_by_id:
        known = ", ".join(program.sources_by_id)
        raise DenarSourceError(
            f"source {source!r} не объявлен в программе"
            + (f" (доступны: {known})" if known else ""),
            line=None,
            source_id=source,
            dish=dish_name,
        )

    norms: dict[str, Norm] = {
        norm.item: norm for norm in program.norms if norm.dish == dish_name
    }
    prices_by_item: dict[str, list[Price]] = {}
    for price in program.prices:
        prices_by_item.setdefault(price.item, []).append(price)

    selections: list[tuple[str, Price, Norm]] = []
    for item in rule.items:
        norm = norms.get(item)
        if norm is None:
            raise DenarNormError(
                f"для item {item!r} из rule блюда {dish_name!r} нет norm",
                line=rule.line,
                item=item,
                dish=dish_name,
            )
        item_prices = prices_by_item.get(item, [])
        if source is None:
            if not item_prices:
                raise DenarSourceError(
                    f"для item {item!r} из rule блюда {dish_name!r} нет цены "
                    f"ни в одном source",
                    line=rule.line,
                    item=item,
                    source_id=None,
                    dish=dish_name,
                )
            price = item_prices[0]
        else:
            price = next((p for p in item_prices if p.source == source), None)
            if price is None:
                raise DenarSourceError(
                    f"для item {item!r} из rule блюда {dish_name!r} нет цены "
                    f"в source {source!r} (тихого отката на другой source нет)",
                    line=rule.line,
                    item=item,
                    source_id=source,
                    dish=dish_name,
                )
        if price.unit is not norm.qty.unit:
            raise DenarUnitMismatchError(
                f"item {item!r}: единица цены {price.unit.value} "
                f"(строка {price.line}) не совпадает с единицей norm "
                f"{norm.qty.unit.value} (строка {norm.line})",
                line=norm.line,
                item=item,
                price_unit=price.unit,
                norm_unit=norm.qty.unit,
                price_line=price.line,
                norm_line=norm.line,
            )
        selections.append((item, price, norm))

    rule_items = set(rule.items)
    for norm in norms.values():
        if norm.item not in rule_items:
            raise DenarNormError(
                f"norm блюда {dish_name!r} для item {norm.item!r} "
                f"не указан в rule",
                line=norm.line,
                item=norm.item,
                dish=dish_name,
            )

    yld = _find_yield(program, rule)
    require_portion(yld.qty)  # yield обязан быть в portion

    # --- расчёт ------------------------------------------------------------
    item_costs: list[ItemCost] = []
    trace: list[str] = []
    total = Money(0)
    for item, price, norm in selections:
        rate = Rate(price.money, price.unit)
        cost = rate * norm.qty
        total = total + cost
        item_costs.append(
            ItemCost(
                item=item,
                price=rate,
                norm=norm.qty,
                cost=cost,
                source_id=price.source,
            )
        )
        trace.append(trace_item(item, rate, norm.qty, cost, price.source))

    cost_per_portion = total
    trace.append(trace_total(cost_per_portion))

    round_stmt = next((r for r in program.rounds if r.dish == dish_name), None)
    if round_stmt is not None:
        rounded = _round_money(cost_per_portion, round_stmt.digits)
        trace.append(
            trace_round(dish_name, round_stmt.digits, cost_per_portion, rounded)
        )
        cost_per_portion = rounded

    check_results: list[CheckResult] = []
    for check in program.checks:
        if check.dish != dish_name:
            continue
        check_results.append(
            _run_check(
                check, cost_per_portion, trace, raise_on_check=raise_on_check
            )
        )

    cost_batch = cost_per_portion * yld.qty.value
    trace.append(trace_batch(cost_per_portion, yld.qty, cost_batch))

    return EvaluationResult(
        dish=dish_name,
        cost_per_portion=cost_per_portion,
        cost_batch=cost_batch,
        yield_qty=yld.qty,
        items=item_costs,
        trace=trace,
        checks=check_results,
        source_id=source,
    )


def _run_check(
    check: Check, actual: Money, trace: list[str], *, raise_on_check: bool = True
) -> CheckResult:
    """Выполняет один ``check``.

    Ложное условие: при ``raise_on_check=True`` — ``DenarCheckError``; при
    ``False`` — ``CheckResult(ok=False)`` и шаг ``trace`` «не выполнено».
    """
    op_func = _CHECK_FUNCS.get(check.op)
    if op_func is None:
        raise DenarEvalError(
            f"недопустимая операция check {check.op!r}", line=check.line
        )
    ok = op_func(actual.kopecks, check.money.kopecks)
    if not ok and raise_on_check:
        if check.message:
            message = (
                f"{check.message} (check {check.dish}: "
                f"{actual} {check.op} {check.money} — не выполнено)"
            )
        else:
            message = (
                f"check {check.dish}: {actual} {check.op} {check.money} "
                f"— не выполнено"
            )
        raise DenarCheckError(
            message,
            line=check.line,
            dish=check.dish,
            op=check.op,
            actual=actual,
            expected=check.money,
            user_message=check.message,
        )
    text = trace_check(check.dish, check.op, actual, check.money, ok=ok)
    trace.append(text)
    return CheckResult(
        dish=check.dish,
        op=check.op,
        expected=check.money,
        actual=actual,
        ok=ok,
        message=check.message,
        line=check.line,
        text=text,
    )
