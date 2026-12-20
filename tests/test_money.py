"""Тесты типа Money (шаг 2)."""

from dataclasses import FrozenInstanceError
from decimal import Decimal

import pytest

from denar.money import (
    DenarTypeError,
    Money,
    MoneyFormatError,
    format_money,
    parse_money,
)


class TestParse:
    @pytest.mark.parametrize(
        ("text", "kopecks"),
        [
            ("100,55", 10055),
            ("100.55", 10055),
            ("100", 10000),
            ("0", 0),
            ("0,05", 5),
            ("0.5", 50),
            ("0,5", 50),
            ("-1,20", -120),
            ("+2,00", 200),
            (" 100,55 ", 10055),
            ("1111,80", 111180),
        ],
    )
    def test_parse_valid(self, text, kopecks):
        assert parse_money(text) == Money(kopecks)
        assert Money.parse(text) == Money(kopecks)

    @pytest.mark.parametrize(
        "text",
        [
            "",
            "   ",
            "abc",
            "100,555",
            "100.555",
            "1,2,3",
            "1.2.3",
            "100,",
            ",50",
            "1 000,55",
            "--5",
        ],
    )
    def test_parse_invalid(self, text):
        with pytest.raises(MoneyFormatError):
            parse_money(text)

    def test_parse_rejects_non_str(self):
        with pytest.raises(DenarTypeError):
            Money.parse(10055)  # type: ignore[arg-type]


class TestConstruct:
    def test_kopecks_int(self):
        assert Money(10055).kopecks == 10055

    @pytest.mark.parametrize("bad", [100.55, "100,55", True, Decimal("1")])
    def test_rejects_non_int(self, bad):
        with pytest.raises(DenarTypeError):
            Money(bad)

    def test_immutable(self):
        money = Money(100)
        with pytest.raises(FrozenInstanceError):
            money.kopecks = 200  # type: ignore[misc]


class TestFormat:
    @pytest.mark.parametrize(
        ("kopecks", "text"),
        [
            (10055, "100,55"),
            (5, "0,05"),
            (50, "0,50"),
            (0, "0,00"),
            (-120, "-1,20"),
            (-5, "-0,05"),
            (111180, "1111,80"),
            (1110, "11,10"),
        ],
    )
    def test_format(self, kopecks, text):
        money = Money(kopecks)
        assert money.format() == text
        assert str(money) == text
        assert format_money(money) == text

    def test_roundtrip(self):
        for kopecks in (0, 5, 10055, -120, 111180):
            money = Money(kopecks)
            assert Money.parse(str(money)) == money

    def test_format_money_rejects_non_money(self):
        with pytest.raises(DenarTypeError):
            format_money(10055)  # type: ignore[arg-type]


class TestAddSub:
    def test_add(self):
        assert Money(10055) + Money(5) == Money(10060)

    def test_sub(self):
        assert Money(10055) - Money(55) == Money(10000)

    def test_sub_negative_result(self):
        assert Money(5) - Money(10) == Money(-5)

    def test_neg_and_abs(self):
        assert -Money(120) == Money(-120)
        assert abs(Money(-120)) == Money(120)

    @pytest.mark.parametrize("other", [5, Decimal("5"), "5", None])
    def test_add_sub_reject_non_money(self, other):
        with pytest.raises(DenarTypeError):
            Money(100) + other  # type: ignore[operator]
        with pytest.raises(DenarTypeError):
            Money(100) - other  # type: ignore[operator]

    def test_add_is_not_mutating(self):
        a = Money(100)
        b = Money(200)
        _ = a + b
        assert a == Money(100) and b == Money(200)


class TestMulDiv:
    def test_mul_int(self):
        assert Money(10055) * 3 == Money(30165)
        assert 3 * Money(10055) == Money(30165)

    def test_mul_decimal_exact(self):
        assert Money(52000) * Decimal("0.150") == Money(7800)
        assert Money(3500) * Decimal("0.200") == Money(700)

    def test_mul_half_up(self):
        # 15,00 * 0,005 = 0,075 руб = 7,5 коп. -> 8 коп.
        assert Money(1500) * Decimal("0.005") == Money(8)
        # 45,90 * 0,050 = 2,295 руб = 229,5 коп. -> 230 коп.
        assert Money(4590) * Decimal("0.050") == Money(230)

    def test_mul_negative_scalar(self):
        assert Money(4590) * Decimal("-0.050") == Money(-230)

    def test_mul_zero(self):
        assert Money(10055) * 0 == Money(0)

    @pytest.mark.parametrize("other", [1.5, "2", None, [1]])
    def test_mul_rejects_non_scalar(self, other):
        with pytest.raises(DenarTypeError):
            Money(100) * other  # type: ignore[operator]

    def test_mul_money_is_error(self):
        with pytest.raises(DenarTypeError):
            Money(100) * Money(100)
        with pytest.raises(TypeError):
            Money(100) * Money(100)

    def test_div_int(self):
        assert Money(10000) / 4 == Money(2500)
        assert Money(10000) / Decimal("2.5") == Money(4000)

    def test_div_rounds_half_up(self):
        assert Money(100) / 8 == Money(13)  # 12,5 коп. -> 13
        assert Money(100) / 3 == Money(33)  # 33,33 -> 33

    def test_div_money_is_error(self):
        with pytest.raises(DenarTypeError):
            Money(100) / Money(100)

    def test_div_by_zero(self):
        with pytest.raises(ZeroDivisionError):
            Money(100) / 0
        with pytest.raises(ZeroDivisionError):
            Money(100) / Decimal("0.0")

    @pytest.mark.parametrize("other", [1.5, "2", None])
    def test_div_rejects_non_scalar(self, other):
        with pytest.raises(DenarTypeError):
            Money(100) / other  # type: ignore[operator]


class TestCompare:
    def test_ordering(self):
        assert Money(100) < Money(200)
        assert Money(200) > Money(100)
        assert Money(100) <= Money(100)
        assert Money(100) >= Money(100)
        assert Money(100) == Money(100)
        assert Money(100) != Money(200)

    def test_eq_with_other_type_is_false(self):
        assert Money(100) != 100
        assert not (Money(100) == 100)

    def test_ordering_rejects_non_money(self):
        with pytest.raises(DenarTypeError):
            Money(100) < 200  # type: ignore[operator]
