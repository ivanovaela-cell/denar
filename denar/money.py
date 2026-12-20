"""Денежный тип Money.

Money хранит целое число копеек (``int``).

* ``Money.parse("100,55")`` и ``Money.parse("100.55")`` -> ``Money(10055)``;
* ``str(Money(10055)) == "100,55"``;
* ``Money +/- Money`` — точно, в копейках;
* ``Money * scalar`` и ``Money / scalar`` — с округлением half-up до копейки
  (скаляр — ``int`` или ``Decimal``);
* ``Money * Money``, ``Money / Money``, ``Money + scalar`` — ``DenarTypeError``.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
from typing import Union

__all__ = [
    "DenarTypeError",
    "Money",
    "MoneyFormatError",
    "format_money",
    "parse_money",
]

#: Скаляр, допустимый в операциях с Money.
Scalar = Union[int, Decimal]

_MONEY_RE = re.compile(r"^[+-]?\d+(?:[.,]\d{1,2})?$")


class DenarTypeError(TypeError):
    """Недопустимая операция для типа (например, ``Money * Money``)."""


class MoneyFormatError(ValueError):
    """Строка не является денежным литералом вида ``100,55`` / ``100.55``."""


def parse_money(text: str) -> "Money":
    """Разбирает денежный литерал ``"100,55"`` / ``"100.55"`` в ``Money``."""
    if not isinstance(text, str):
        raise DenarTypeError(
            f"Money.parse ожидает строку, получено {type(text).__name__}: {text!r}"
        )
    source = text.strip()
    if not _MONEY_RE.match(source):
        raise MoneyFormatError(
            f"Некорректный денежный литерал {text!r}: ожидается число вида 100,55 "
            f"(разделитель ',' или '.', не более 2 знаков после)"
        )
    value = Decimal(source.replace(",", "."))
    kopecks = int((value * 100).to_integral_value(rounding=ROUND_HALF_UP))
    return Money(kopecks)


def format_money(money: "Money") -> str:
    """Форматирует ``Money`` как ``"100,55"``."""
    if not isinstance(money, Money):
        raise DenarTypeError(
            f"format_money ожидает Money, получено {type(money).__name__}"
        )
    return money.format()


def _scalar_type_error(value: object, op: str) -> DenarTypeError:
    return DenarTypeError(
        f"Money {op} scalar: ожидается int или Decimal, "
        f"получено {type(value).__name__}: {value!r}"
    )


def _as_scalar(value: object, op: str) -> Decimal:
    """Проверяет скаляр для операций ``Money * scalar`` / ``Money / scalar``."""
    if isinstance(value, bool) or not isinstance(value, (int, Decimal)):
        raise _scalar_type_error(value, op)
    scalar = Decimal(value) if isinstance(value, int) else value
    if not scalar.is_finite():
        raise DenarTypeError(f"Money {op} scalar: скаляр должен быть конечным числом")
    return scalar


@dataclass(frozen=True)
class Money:
    """Денежная сумма: целое число копеек."""

    kopecks: int

    def __post_init__(self) -> None:
        if isinstance(self.kopecks, bool) or not isinstance(self.kopecks, int):
            raise DenarTypeError(
                f"Money хранит целое число копеек, получено "
                f"{type(self.kopecks).__name__}: {self.kopecks!r}"
            )

    # --- разбор и формат -------------------------------------------------

    @classmethod
    def parse(cls, text: str) -> "Money":
        """``Money.parse("100,55")`` -> ``Money(10055)``."""
        return parse_money(text)

    def format(self) -> str:
        """Строка вида ``"100,55"`` (запятая, всегда 2 знака копеек)."""
        sign = "-" if self.kopecks < 0 else ""
        rubles, kopecks = divmod(abs(self.kopecks), 100)
        return f"{sign}{rubles},{kopecks:02d}"

    def __str__(self) -> str:
        return self.format()

    # --- арифметика -----------------------------------------------------

    def __add__(self, other: object) -> "Money":
        if not isinstance(other, Money):
            raise DenarTypeError(
                f"Money + {type(other).__name__} не поддерживается: ожидается Money"
            )
        return Money(self.kopecks + other.kopecks)

    def __sub__(self, other: object) -> "Money":
        if not isinstance(other, Money):
            raise DenarTypeError(
                f"Money - {type(other).__name__} не поддерживается: ожидается Money"
            )
        return Money(self.kopecks - other.kopecks)

    def __neg__(self) -> "Money":
        return Money(-self.kopecks)

    def __abs__(self) -> "Money":
        return Money(abs(self.kopecks))

    def __mul__(self, other: object) -> "Money":
        if isinstance(other, Money):
            raise DenarTypeError(
                "Money * Money не поддерживается: нельзя умножать деньги на деньги"
            )
        scalar = _as_scalar(other, "*")
        result = Decimal(self.kopecks) * scalar
        return Money(int(result.quantize(Decimal(1), rounding=ROUND_HALF_UP)))

    def __rmul__(self, other: object) -> "Money":
        return self.__mul__(other)

    def __truediv__(self, other: object) -> "Money":
        if isinstance(other, Money):
            raise DenarTypeError(
                "Money / Money не поддерживается: нельзя делить деньги на деньги"
            )
        if not isinstance(other, bool) and isinstance(other, (int, Decimal)):
            scalar = _as_scalar(other, "/")
            if scalar == 0:
                raise ZeroDivisionError("Деление Money на ноль")
            result = Decimal(self.kopecks) / scalar
            return Money(int(result.quantize(Decimal(1), rounding=ROUND_HALF_UP)))
        # Прочие типы могут поддержать обратное деление (например, Qty -> Rate).
        if not isinstance(other, (bool, float, complex)) and hasattr(
            type(other), "__rtruediv__"
        ):
            return NotImplemented
        raise _scalar_type_error(other, "/")

    # --- сравнения ------------------------------------------------------

    def _require_money(self, other: object, op: str) -> "Money":
        if not isinstance(other, Money):
            raise DenarTypeError(
                f"Money {op} {type(other).__name__} не поддерживается: ожидается Money"
            )
        return other

    def __lt__(self, other: object) -> bool:
        return self.kopecks < self._require_money(other, "<").kopecks

    def __le__(self, other: object) -> bool:
        return self.kopecks <= self._require_money(other, "<=").kopecks

    def __gt__(self, other: object) -> bool:
        return self.kopecks > self._require_money(other, ">").kopecks

    def __ge__(self, other: object) -> bool:
        return self.kopecks >= self._require_money(other, ">=").kopecks
