"""Тесты единиц измерения и размерных величин (шаг 3)."""

from decimal import Decimal

import pytest

from denar.money import DenarTypeError, Money
from denar.units import (
    DenarUnitError,
    Qty,
    QtyFormatError,
    Rate,
    Unit,
    parse_qty,
    require_portion,
)


class TestUnit:
    @pytest.mark.parametrize(
        ("text", "unit"),
        [("kg", Unit.KG), ("l", Unit.L), ("pcs", Unit.PCS), ("portion", Unit.PORTION)],
    )
    def test_valid_units(self, text, unit):
        assert Unit(text) is unit
        assert Unit.parse(text) is unit
        assert str(unit) == text

    def test_parse_strips_spaces(self):
        assert Unit.parse("  l ") is Unit.L

    @pytest.mark.parametrize("text", ["g", "KG", "кг", "", "liter"])
    def test_unknown_unit(self, text):
        with pytest.raises(DenarUnitError):
            Unit(text)
        with pytest.raises(DenarUnitError):
            Unit.parse(text)

    @pytest.mark.parametrize("bad", [1.5, None, 1])
    def test_parse_rejects_non_str(self, bad):
        with pytest.raises(DenarUnitError):
            Unit.parse(bad)


class TestQtyConstruct:
    def test_from_decimal_and_int(self):
        qty = Qty(Decimal("0.150"), Unit.KG)
        assert qty.value == Decimal("0.150")
        assert qty.unit is Unit.KG
        int_qty = Qty(10, "portion")
        assert int_qty.value == Decimal("10")
        assert isinstance(int_qty.value, Decimal)
        assert int_qty.unit is Unit.PORTION

    @pytest.mark.parametrize(
        "bad", [0.150, 1.5, "0,150", True, Decimal("NaN"), Decimal("Infinity")]
    )
    def test_rejects_bad_value(self, bad):
        with pytest.raises(DenarTypeError):
            Qty(bad, Unit.KG)

    @pytest.mark.parametrize("bad_unit", [1.5, None, ["kg"]])
    def test_rejects_bad_unit_type(self, bad_unit):
        with pytest.raises(DenarTypeError):
            Qty(Decimal(1), bad_unit)

    def test_rejects_unknown_unit_str(self):
        with pytest.raises(DenarUnitError):
            Qty(Decimal(1), "g")


class TestQtyArithmetic:
    def test_add_same_unit(self):
        result = Qty(Decimal("0.150"), Unit.KG) + Qty(Decimal("0.050"), Unit.KG)
        assert result == Qty(Decimal("0.200"), Unit.KG)
        assert result.unit is Unit.KG

    def test_sub_same_unit(self):
        result = Qty(Decimal("0.150"), Unit.KG) - Qty(Decimal("0.050"), Unit.KG)
        assert result == Qty(Decimal("0.100"), Unit.KG)

    def test_add_sub_mismatch(self):
        with pytest.raises(DenarUnitError) as excinfo:
            Qty(Decimal("0.150"), Unit.KG) + Qty(Decimal("0.300"), Unit.L)
        message = str(excinfo.value)
        assert "kg" in message and "l" in message
        with pytest.raises(DenarUnitError):
            Qty(Decimal("0.150"), Unit.KG) - Qty(Decimal("1"), Unit.PCS)

    def test_add_sub_reject_non_qty(self):
        with pytest.raises(DenarTypeError):
            Qty(Decimal("1"), Unit.KG) + 1
        with pytest.raises(DenarTypeError):
            Qty(Decimal("1"), Unit.KG) - Money(100)

    def test_mul_scalar(self):
        qty = Qty(Decimal("0.150"), Unit.KG)
        assert qty * 2 == Qty(Decimal("0.300"), Unit.KG)
        assert 2 * qty == Qty(Decimal("0.300"), Unit.KG)
        assert qty * Decimal("0.5") == Qty(Decimal("0.075"), Unit.KG)

    @pytest.mark.parametrize(
        "other", [1.5, "2", None, Qty(Decimal(1), Unit.KG), Money(100)]
    )
    def test_mul_rejects_non_scalar(self, other):
        with pytest.raises(DenarTypeError):
            Qty(Decimal(1), Unit.KG) * other

    def test_div_scalar(self):
        assert Qty(Decimal("1.000"), Unit.KG) / 2 == Qty(Decimal("0.5"), Unit.KG)
        assert Qty(Decimal("0.300"), Unit.L) / Decimal("0.3") == Qty(
            Decimal("1"), Unit.L
        )

    def test_div_by_zero(self):
        with pytest.raises(ZeroDivisionError):
            Qty(Decimal(1), Unit.KG) / 0
        with pytest.raises(ZeroDivisionError):
            Qty(Decimal(1), Unit.KG) / Decimal("0.0")

    @pytest.mark.parametrize(
        "other", [1.5, "2", Qty(Decimal(1), Unit.KG), Money(100)]
    )
    def test_div_rejects_non_scalar(self, other):
        with pytest.raises(DenarTypeError):
            Qty(Decimal(1), Unit.KG) / other


class TestQtyFormatParse:
    def test_format(self):
        assert Qty(Decimal("0.150"), Unit.KG).format() == "0,150 kg"
        assert str(Qty(Decimal("10"), Unit.PORTION)) == "10 portion"
        assert str(Qty(Decimal("0.5"), Unit.L)) == "0,5 l"

    @pytest.mark.parametrize(
        ("text", "qty"),
        [
            ("0,150 kg", Qty(Decimal("0.150"), Unit.KG)),
            ("0.150 kg", Qty(Decimal("0.150"), Unit.KG)),
            ("10 portion", Qty(Decimal("10"), Unit.PORTION)),
            ("  2  pcs ", Qty(Decimal("2"), Unit.PCS)),
            ("0,010 l", Qty(Decimal("0.010"), Unit.L)),
        ],
    )
    def test_parse_valid(self, text, qty):
        assert parse_qty(text) == qty
        assert Qty.parse(text) == qty

    def test_roundtrip(self):
        for qty in (
            Qty(Decimal("0.150"), Unit.KG),
            Qty(Decimal("10"), Unit.PORTION),
            Qty(Decimal("0.005"), Unit.KG),
        ):
            assert Qty.parse(qty.format()) == qty

    @pytest.mark.parametrize("text", ["", "abc", "10", "kg 10", "10,5,5 kg"])
    def test_parse_bad_format(self, text):
        with pytest.raises(QtyFormatError):
            parse_qty(text)

    def test_parse_unknown_unit(self):
        with pytest.raises(DenarUnitError):
            parse_qty("10 кг")

    def test_parse_rejects_non_str(self):
        with pytest.raises(DenarTypeError):
            Qty.parse(10)



class TestRate:
    def test_construct(self):
        rate = Rate(Money(4590), Unit.KG)
        assert rate.money == Money(4590)
        assert rate.unit is Unit.KG
        assert str(rate) == "45,90 per kg"

    def test_unit_from_str(self):
        assert Rate(Money(100), "l") == Rate(Money(100), Unit.L)

    @pytest.mark.parametrize("bad", [45.90, "45,90", 100, None])
    def test_rejects_non_money(self, bad):
        with pytest.raises(DenarTypeError):
            Rate(bad, Unit.KG)

    def test_rejects_bad_unit(self):
        with pytest.raises(DenarTypeError):
            Rate(Money(100), 1.5)
        with pytest.raises(DenarUnitError):
            Rate(Money(100), "g")


class TestRateTimesQty:
    def test_matching_units(self):
        flour = Rate(Money(4590), Unit.KG)
        assert flour * Qty(Decimal("0.050"), Unit.KG) == Money(230)
        salt = Rate(Money(1500), Unit.KG)
        assert salt * Qty(Decimal("0.005"), Unit.KG) == Money(8)
        oil = Rate(Money(18000), Unit.L)
        assert oil * Qty(Decimal("0.010"), Unit.L) == Money(180)

    def test_mismatch_reports_both_units(self):
        with pytest.raises(DenarUnitError) as excinfo:
            Rate(Money(18000), Unit.L) * Qty(Decimal("0.150"), Unit.KG)
        message = str(excinfo.value)
        assert "rate per l" in message
        assert "qty in kg" in message

    def test_rate_times_non_qty(self):
        with pytest.raises(DenarTypeError):
            Rate(Money(100), Unit.KG) * 2
        with pytest.raises(DenarTypeError):
            Rate(Money(100), Unit.KG) * Money(100)

    def test_qty_times_rate_is_error(self):
        with pytest.raises(DenarTypeError):
            Qty(Decimal("0.150"), Unit.KG) * Rate(Money(4590), Unit.KG)


class TestMoneyDivQty:
    def test_money_div_qty_gives_rate(self):
        rate = Money(15000) / Qty(Decimal("0.150"), Unit.KG)
        assert rate == Rate(Money(100000), Unit.KG)
        assert rate.unit is Unit.KG

    def test_rounding_half_up(self):
        rate = Money(10000) / Qty(Decimal("3"), Unit.PCS)
        assert rate == Rate(Money(3333), Unit.PCS)  # 3333,33 -> 3333

    def test_roundtrip_rate_times_qty(self):
        qty = Qty(Decimal("0.150"), Unit.KG)
        rate = Money(15000) / qty
        assert rate * Qty(Decimal("0.300"), Unit.KG) == Money(30000)

    def test_zero_qty(self):
        with pytest.raises(ZeroDivisionError):
            Money(100) / Qty(Decimal(0), Unit.KG)

    def test_qty_div_money_is_error(self):
        with pytest.raises(DenarTypeError):
            Qty(Decimal(1), Unit.KG) / Money(100)


class TestRequirePortion:
    def test_portion_ok(self):
        qty = Qty(Decimal(10), Unit.PORTION)
        assert require_portion(qty) is qty

    def test_non_portion(self):
        with pytest.raises(DenarUnitError):
            require_portion(Qty(Decimal(10), Unit.KG))

    def test_rejects_non_qty(self):
        with pytest.raises(DenarTypeError):
            require_portion("10 portion")

