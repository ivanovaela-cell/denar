"""Тесты вычисления .den (шаг 5): evaluator + provenance."""

from decimal import Decimal
from pathlib import Path

import pytest

from denar.evaluator import (
    DenarCheckError,
    DenarEvalError,
    DenarNormError,
    DenarSourceError,
    DenarUnitMismatchError,
    DenarYieldError,
    EvaluationResult,
    evaluate,
)
from denar.money import DenarTypeError, Money
from denar.parser import Program, parse, parse_file
from denar.provenance import CheckResult, ItemCost
from denar.units import DenarUnitError, Qty, Rate, Unit

BORSCHT = Path(__file__).resolve().parents[1] / "examples" / "borscht.den"


def borscht_text() -> str:
    return BORSCHT.read_text(encoding="utf-8")


def build_program(
    *extra: str, a_price: str = "10,00", b_price: str = "3,00"
) -> Program:
    """Мини-программа: a (1 kg), b (0,5 kg), yield 4 portion; ``extra`` — после rule."""
    lines = [
        'source s "Магазин" date "2026-01-01"',
        f"price a {a_price} per kg from s",
        f"price b {b_price} per kg from s",
        "yield d 4 portion",
        "norm d a 1 kg per portion",
        "norm d b 0,5 kg per portion",
        "rule d = sum(a, b)",
        *extra,
    ]
    return parse("\n".join(lines) + "\n")


@pytest.fixture(scope="module")
def borscht() -> Program:
    return parse_file(BORSCHT)


class TestSynthetic:
    def test_cost_breakdown(self):
        result = evaluate(build_program())
        assert isinstance(result, EvaluationResult)
        assert result.dish == "d"
        assert result.source_id is None
        assert result.items == [
            ItemCost(
                item="a",
                price=Rate(Money(1000), Unit.KG),
                norm=Qty(Decimal("1"), Unit.KG),
                cost=Money(1000),
                source_id="s",
            ),
            ItemCost(
                item="b",
                price=Rate(Money(300), Unit.KG),
                norm=Qty(Decimal("0.5"), Unit.KG),
                cost=Money(150),
                source_id="s",
            ),
        ]
        assert result.cost_per_portion == Money(1150)
        assert result.cost_batch == Money(4600)
        assert result.yield_qty == Qty(Decimal("4"), Unit.PORTION)
        assert result.checks == []

    def test_item_cost_half_up(self):
        result = evaluate(build_program(b_price="3,33"))
        # b: 3,33 × 0,5 = 1,665 -> 1,67 (half-up до копейки)
        assert result.items[1].cost == Money(167)
        assert result.cost_per_portion == Money(1167)

    def test_trace_steps(self):
        result = evaluate(build_program())
        assert result.trace == [
            "a: 10,00 per kg × 1 kg = 10,00 (source: s)",
            "b: 3,00 per kg × 0,5 kg = 1,50 (source: s)",
            "Итого на порцию: 11,50",
            "Партия: 11,50 × 4 portion = 46,00",
        ]

    def test_check_ok_recorded(self):
        result = evaluate(build_program('check d <= 11,50 "ок"'))
        (check,) = result.checks
        assert isinstance(check, CheckResult)
        assert check.dish == "d"
        assert check.op == "<="
        assert check.expected == Money(1150)
        assert check.actual == Money(1150)
        assert check.ok is True
        assert check.message == "ок"
        assert check.line == 8
        assert check.text == "check d <= 11,50: 11,50 <= 11,50 — выполнено"
        assert check.text in result.trace


class TestBorschtMarket:
    def test_result_market(self, borscht):
        result = evaluate(borscht, source="market")
        assert result.dish == "borscht"
        assert result.source_id == "market"
        assert result.cost_per_portion == Money(11288)
        assert result.cost_batch == Money(112880)
        assert result.yield_qty == Qty(Decimal("10"), Unit.PORTION)
        assert len(result.items) == 11
        assert len(result.checks) == 1
        (check,) = result.checks
        assert check.ok is True
        assert check.op == "<="
        assert check.expected == Money(13000)
        assert check.actual == Money(11288)

    def test_items_market(self, borscht):
        result = evaluate(borscht, source="market")
        by_item = {item.item: item for item in result.items}
        assert by_item["salt"] == ItemCost(
            item="salt",
            price=Rate(Money(1500), Unit.KG),
            norm=Qty(Decimal("0.005"), Unit.KG),
            cost=Money(8),  # 15,00 × 0,005 = 0,075 -> 0,08
            source_id="market",
        )
        assert by_item["flour"].cost == Money(230)  # 2,295 -> 2,30
        assert by_item["beef"].cost == Money(7800)
        assert all(item.source_id == "market" for item in result.items)
        assert sum(item.cost.kopecks for item in result.items) == 11288

    def test_trace_market(self, borscht):
        result = evaluate(borscht, source="market")
        assert result.trace[0] == (
            "beef: 520,00 per kg × 0,150 kg = 78,00 (source: market)"
        )
        assert sum("(source: market)" in step for step in result.trace) == 11
        assert "Итого на порцию: 112,88" in result.trace
        assert "round borscht 2: 112,88 → 112,88" in result.trace
        assert (
            "check borscht <= 130,00: 112,88 <= 130,00 — выполнено"
            in result.trace
        )
        assert result.trace[-1] == "Партия: 112,88 × 10 portion = 1128,80"
        assert len(result.trace) == 11 + 4  # items + итог + round + check + партия

    def test_result_market2(self, borscht):
        result = evaluate(borscht, source="market2")
        assert result.source_id == "market2"
        assert result.cost_per_portion == Money(11318)
        assert result.cost_batch == Money(113180)
        assert result.checks[0].ok is True
        assert all(item.source_id == "market2" for item in result.items)
        assert "(source: market2)" in result.trace[0]

    def test_market2_diff(self, borscht):
        market = evaluate(borscht, source="market")
        market2 = evaluate(borscht, source="market2")
        assert market2.cost_per_portion - market.cost_per_portion == Money(30)
        assert market2.cost_batch - market.cost_batch == Money(300)
        flour = {item.item: item for item in market2.items}["flour"]
        assert flour.cost == Money(260)  # 52,00 × 0,050

    def test_default_source_takes_first_price(self, borscht):
        result = evaluate(borscht)
        assert result.source_id is None
        assert result.cost_per_portion == Money(11288)
        assert all(item.source_id == "market" for item in result.items)
        assert all("(source: market)" in step for step in result.trace[:11])

    def test_unknown_source(self, borscht):
        with pytest.raises(DenarSourceError) as excinfo:
            evaluate(borscht, source="нет_такого")
        err = excinfo.value
        assert err.source_id == "нет_такого"
        assert err.line is None
        assert "нет_такого" in str(err)


class TestValidation:
    def test_missing_norm(self):
        program = parse(
            'source s "S"\n'
            "price a 1,00 per kg from s\n"
            "price b 2,00 per kg from s\n"
            "yield d 1 portion\n"
            "norm d a 1 kg per portion\n"
            "rule d = sum(a, b)\n"
        )
        with pytest.raises(DenarNormError) as excinfo:
            evaluate(program)
        err = excinfo.value
        assert err.line == 6
        assert err.item == "b"
        assert err.dish == "d"
        assert str(err).startswith("Строка 6: ")

    def test_extra_norm_not_in_rule(self):
        program = parse(
            'source s "S"\n'
            "price a 1,00 per kg from s\n"
            "price b 2,00 per kg from s\n"
            "yield d 1 portion\n"
            "norm d a 1 kg per portion\n"
            "norm d b 1 kg per portion\n"
            "rule d = sum(a)\n"
        )
        with pytest.raises(DenarNormError) as excinfo:
            evaluate(program)
        err = excinfo.value
        assert err.line == 6
        assert err.item == "b"

    def test_missing_price_in_any_source(self):
        program = parse(
            'source s "S"\n'
            "price a 1,00 per kg from s\n"
            "yield d 1 portion\n"
            "norm d a 1 kg per portion\n"
            "norm d b 1 kg per portion\n"
            "rule d = sum(a, b)\n"
        )
        with pytest.raises(DenarSourceError) as excinfo:
            evaluate(program)
        err = excinfo.value
        assert err.line == 6
        assert err.item == "b"
        assert err.source_id is None
        assert "ни в одном source" in str(err)

    def test_missing_price_in_selected_source_no_fallback(self):
        program = parse(
            'source s1 "A"\n'
            'source s2 "B"\n'
            "price a 1,00 per kg from s1\n"
            "price b 2,00 per kg from s1\n"
            "price a 3,00 per kg from s2\n"
            "yield d 1 portion\n"
            "norm d a 1 kg per portion\n"
            "norm d b 1 kg per portion\n"
            "rule d = sum(a, b)\n"
        )
        with pytest.raises(DenarSourceError) as excinfo:
            evaluate(program, source="s2")
        err = excinfo.value
        assert err.line == 9
        assert err.item == "b"
        assert err.source_id == "s2"
        assert "s2" in str(err)
        assert "отката" in str(err)

    def test_unit_mismatch(self):
        program = parse(
            'source s "S"\n'
            "price a 100,00 per kg from s\n"
            "yield d 1 portion\n"
            "norm d a 1 l per portion\n"
            "rule d = sum(a)\n"
        )
        with pytest.raises(DenarUnitMismatchError) as excinfo:
            evaluate(program)
        err = excinfo.value
        assert isinstance(err, DenarUnitError)
        assert err.line == 4
        assert err.norm_line == 4
        assert err.price_line == 2
        assert err.price_unit is Unit.KG
        assert err.norm_unit is Unit.L
        text = str(err)
        assert "kg" in text and " l " in text
        assert "Строка 4" in text

    def test_missing_yield(self):
        program = parse(
            'source s "S"\n'
            "price a 1,00 per kg from s\n"
            "norm d a 1 kg per portion\n"
            "rule d = sum(a)\n"
        )
        with pytest.raises(DenarYieldError) as excinfo:
            evaluate(program)
        err = excinfo.value
        assert err.line == 4
        assert err.dish == "d"

    def test_multiple_rules_require_dish(self):
        program = parse(
            'source s "S"\n'
            "price a 1,00 per kg from s\n"
            "price b 2,00 per kg from s\n"
            "yield d1 2 portion\n"
            "yield d2 3 portion\n"
            "norm d1 a 1 kg per portion\n"
            "norm d2 b 1 kg per portion\n"
            "rule d1 = sum(a)\n"
            "rule d2 = sum(b)\n"
        )
        with pytest.raises(DenarEvalError):
            evaluate(program)
        d1 = evaluate(program, dish="d1")
        assert d1.cost_per_portion == Money(100)
        assert d1.cost_batch == Money(200)
        d2 = evaluate(program, dish="d2")
        assert d2.cost_per_portion == Money(200)
        assert d2.cost_batch == Money(600)
        with pytest.raises(DenarEvalError):
            evaluate(program, dish="нет")


class TestRound:
    def test_without_round_no_round_step(self):
        result = evaluate(build_program())
        assert not any(step.startswith("round ") for step in result.trace)

    def test_round_0_to_rubles_half_up(self):
        # 11,00 + 3,00 × 0,5 = 12,50 -> 13,00 (half-up; half-even дал бы 12,00)
        result = evaluate(build_program("round d 0", a_price="11,00"))
        assert result.cost_per_portion == Money(1300)
        assert result.cost_batch == Money(5200)
        assert "round d 0: 12,50 → 13,00" in result.trace

    def test_round_1_to_ten_kopecks(self):
        # 10,00 + 3,33 × 0,5 = 10,00 + 1,67 = 11,67 -> 11,70
        result = evaluate(build_program("round d 1", b_price="3,33"))
        assert result.cost_per_portion == Money(1170)
        assert result.cost_batch == Money(4680)
        assert "round d 1: 11,67 → 11,70" in result.trace

    def test_round_2_keeps_kopecks_but_records_step(self):
        result = evaluate(build_program("round d 2", b_price="3,33"))
        assert result.cost_per_portion == Money(1167)
        assert "round d 2: 11,67 → 11,67" in result.trace

    def test_batch_uses_rounded_portion(self):
        result = evaluate(build_program("round d 0"))
        # 11,50 -> 12,00; партия 12,00 × 4 = 48,00
        assert result.cost_batch == Money(4800)
        assert result.trace[-1] == "Партия: 12,00 × 4 portion = 48,00"


class TestCheck:
    def test_check_compares_after_round(self):
        program = build_program(
            "round d 0", 'check d == 12,00 "после округления"'
        )
        without_round = build_program('check d == 12,00 "после округления"')
        with pytest.raises(DenarCheckError):
            evaluate(without_round)
        result = evaluate(program)
        assert result.cost_per_portion == Money(1200)
        assert result.checks[0].ok is True
        assert result.checks[0].actual == Money(1200)

    def test_check_false_borscht(self):
        program = parse(borscht_text().replace("<= 130,00", "<= 100,00"))
        with pytest.raises(DenarCheckError) as excinfo:
            evaluate(program, source="market")
        err = excinfo.value
        assert err.line == 45
        assert (
            "Себестоимость порции борща не должна превышать 130 руб" in str(err)
        )
        assert "112,88 <= 100,00 — не выполнено" in str(err)
        assert err.dish == "borscht"
        assert err.op == "<="
        assert err.actual == Money(11288)
        assert err.expected == Money(10000)
        assert (
            err.user_message
            == "Себестоимость порции борща не должна превышать 130 руб"
        )

    def test_check_false_without_message(self):
        program = build_program("check d >= 50,00")
        with pytest.raises(DenarCheckError) as excinfo:
            evaluate(program)
        err = excinfo.value
        assert err.line == 8
        assert err.user_message is None
        assert str(err) == "Строка 8: check d: 11,50 >= 50,00 — не выполнено"

    def test_check_not_equal_fails(self):
        program = build_program("check d != 11,50")
        with pytest.raises(DenarCheckError):
            evaluate(program)

    def test_multiple_checks_recorded(self):
        program = build_program("check d >= 10,00", "check d != 0,00")
        result = evaluate(program)
        assert [check.op for check in result.checks] == [">=", "!="]
        assert all(check.ok for check in result.checks)
        assert [check.line for check in result.checks] == [8, 9]
        trace_check_steps = [s for s in result.trace if s.startswith("check ")]
        assert len(trace_check_steps) == 2

    def test_raise_on_check_false_borscht(self):
        # шаг 7: raise_on_check=False — ложный check не роняет evaluate
        program = parse(borscht_text().replace("<= 130,00", "<= 100,00"))
        with pytest.raises(DenarCheckError):
            evaluate(program, source="market")
        result = evaluate(program, source="market", raise_on_check=False)
        assert result.cost_per_portion == Money(11288)
        assert result.cost_batch == Money(112880)
        check = result.checks[0]
        assert check.ok is False
        assert check.dish == "borscht"
        assert check.op == "<="
        assert check.expected == Money(10000)
        assert check.actual == Money(11288)
        assert check.line == 45
        assert (
            check.message == "Себестоимость порции борща не должна превышать 130 руб"
        )
        assert check.text == (
            "check borscht <= 100,00: 112,88 <= 100,00 — не выполнено"
        )
        assert result.trace[-2] == check.text
        assert result.trace[-1] == "Партия: 112,88 × 10 portion = 1128,80"

    def test_raise_on_check_false_mixed_checks(self):
        program = build_program("check d >= 10,00", "check d <= 5,00")
        result = evaluate(program, raise_on_check=False)
        assert [check.ok for check in result.checks] == [True, False]
        failed = result.checks[1]
        assert failed.expected == Money(500)
        assert failed.actual == Money(1150)
        assert failed.message is None
        assert failed.text == "check d <= 5,00: 11,50 <= 5,00 — не выполнено"
        steps = [s for s in result.trace if s.startswith("check ")]
        assert steps[-1] == failed.text
        with pytest.raises(DenarCheckError):
            evaluate(program)

    def test_raise_on_check_rejects_non_bool(self):
        with pytest.raises(DenarTypeError):
            evaluate(build_program(), raise_on_check="no")  # type: ignore[arg-type]
