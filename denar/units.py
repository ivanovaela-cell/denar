"""Единицы измерения и размерные величины.

* ``Unit`` — ``kg``, ``l``, ``pcs``, ``portion``; неизвестная единица — ``DenarUnitError``.
* ``Qty(value, unit)`` — количество; value — ``int`` или ``Decimal`` (``float`` отклоняется).
* ``Rate(money, unit)`` — цена за единицу.
* ``Rate * Qty -> Money`` — только при совпадении единиц; иначе ``DenarUnitError``
  с указанием обеих единиц.
* ``Money / Qty -> Rate`` — единица результата равна единице ``Qty``.
* ``require_portion(qty)`` — проверка, что ``yield`` выражен в ``portion``.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from decimal import Decimal
from enum import StrEnum

from .money import DenarTypeError, Money

__all__ = [
    "DenarUnitError",
    "Qty",
    "QtyFormatError",
    "Rate",
    "Unit",
    "parse_qty",
    "require_portion",
]


class DenarUnitError(ValueError):
    """Неизвестная единица измерения или несовместимые единицы."""


class QtyFormatError(ValueError):
    """Строка не является количеством вида ``"0,150 kg"``."""


class Unit(StrEnum):
    """Единицы измерения языка Denar."""

    KG = "kg"
    L = "l"
    PCS = "pcs"
    PORTION = "portion"

    @classmethod
    def _missing_(cls, value: object) -> "Unit":
        raise DenarUnitError(
            f"Неизвестная единица измерения {value!r}: допустимы kg, l, pcs, portion"
        )

    @classmethod
    def parse(cls, text: object) -> "Unit":
        """``Unit.parse("kg")`` -> ``Unit.KG``; неизвестная единица — ошибка."""
        if not isinstance(text, str):
            raise DenarUnitError(
                f"Ожидается единица измерения (kg, l, pcs, portion), получено "
                f"{type(text).__name__}: {text!r}"
            )
        return cls(text.strip())


def _qty_scalar_error(value: object, op: str) -> DenarTypeError:
    return DenarTypeError(
        f"Qty {op} scalar: ожидается int или Decimal, "
        f"получено {type(value).__name__}: {value!r}"
    )


def _as_qty_scalar(value: object, op: str) -> Decimal:
    """Проверяет скаляр для операций ``Qty * scalar`` / ``Qty / scalar``."""
    if isinstance(value, bool) or not isinstance(value, (int, Decimal)):
        raise _qty_scalar_error(value, op)
    scalar = Decimal(value) if isinstance(value, int) else value
    if not scalar.is_finite():
        raise DenarTypeError(f"Qty {op} scalar: скаляр должен быть конечным числом")
    return scalar


@dataclass(frozen=True)
class Qty:
    """Количество: число + единица измерения."""

    value: Decimal
    unit: Unit

    def __post_init__(self) -> None:
        if isinstance(self.value, bool) or not isinstance(self.value, (int, Decimal)):
            raise DenarTypeError(
                f"Qty: value должно быть int или Decimal, получено "
                f"{type(self.value).__name__}: {self.value!r}"
            )
        value = Decimal(self.value) if isinstance(self.value, int) else self.value
        if not value.is_finite():
            raise DenarTypeError("Qty: value должно быть конечным числом")
        object.__setattr__(self, "value", value)
        if not isinstance(self.unit, Unit):
            if isinstance(self.unit, str):
                object.__setattr__(self, "unit", Unit.parse(self.unit))
            else:
                raise DenarTypeError(
                    f"Qty: unit должна быть Unit или строкой из kg, l, pcs, portion, "
                    f"получено {type(self.unit).__name__}: {self.unit!r}"
                )

    def format(self) -> str:
        """Строка вида ``"0,150 kg"``."""
        text = format(self.value, "f")
        if "." in text:
            text = text.replace(".", ",")
        return f"{text} {self.unit.value}"

    def __str__(self) -> str:
        return self.format()

    @classmethod
    def parse(cls, text: str) -> "Qty":
        """``Qty.parse("0,150 kg")`` -> ``Qty(Decimal("0.150"), Unit.KG)``."""
        return parse_qty(text)


    # --- арифметика ---------------------------------------------------------

    def _same_unit(self, other: object, op: str) -> "Qty":
        if not isinstance(other, Qty):
            raise DenarTypeError(
                f"Qty {op} {type(other).__name__} не поддерживается: ожидается Qty"
            )
        if self.unit != other.unit:
            raise DenarUnitError(
                f"Несовместимые единицы: qty in {self.unit.value} {op} "
                f"qty in {other.unit.value}"
            )
        return other

    def __add__(self, other: object) -> "Qty":
        other_qty = self._same_unit(other, "+")
        return Qty(self.value + other_qty.value, self.unit)

    def __sub__(self, other: object) -> "Qty":
        other_qty = self._same_unit(other, "-")
        return Qty(self.value - other_qty.value, self.unit)

    def __mul__(self, other: object) -> "Qty":
        if isinstance(other, (Money, Qty, Rate)):
            raise DenarTypeError(
                f"Qty * {type(other).__name__} не поддерживается: допустим только скаляр"
            )
        scalar = _as_qty_scalar(other, "*")
        return Qty(self.value * scalar, self.unit)

    def __rmul__(self, other: object) -> "Qty":
        return self.__mul__(other)

    def __truediv__(self, other: object) -> "Qty":
        if isinstance(other, (Money, Qty, Rate)):
            raise DenarTypeError(
                f"Qty / {type(other).__name__} не поддерживается: допустим только скаляр"
            )
        scalar = _as_qty_scalar(other, "/")
        if scalar == 0:
            raise ZeroDivisionError("Деление Qty на ноль")
        return Qty(self.value / scalar, self.unit)

    def __rtruediv__(self, other: object) -> "Rate":
        """``Money / Qty -> Rate``: единица результата равна единице Qty."""
        if not isinstance(other, Money):
            raise DenarTypeError(
                f"Money / Qty: слева ожидается Money, получено "
                f"{type(other).__name__}: {other!r}"
            )
        if self.value == 0:
            raise ZeroDivisionError("Деление Money на Qty с нулевым количеством")
        return Rate(other / self.value, self.unit)


@dataclass(frozen=True)
class Rate:
    """Цена за единицу измерения."""

    money: Money
    unit: Unit

    def __post_init__(self) -> None:
        if not isinstance(self.money, Money):
            raise DenarTypeError(
                f"Rate: money должно быть Money, получено "
                f"{type(self.money).__name__}: {self.money!r}"
            )
        if not isinstance(self.unit, Unit):
            if isinstance(self.unit, str):
                object.__setattr__(self, "unit", Unit.parse(self.unit))
            else:
                raise DenarTypeError(
                    f"Rate: unit должна быть Unit или строкой из kg, l, pcs, portion, "
                    f"получено {type(self.unit).__name__}: {self.unit!r}"
                )

    def __mul__(self, other: object) -> Money:
        if not isinstance(other, Qty):
            raise DenarTypeError(
                f"Rate * {type(other).__name__} не поддерживается: ожидается Qty"
            )
        if self.unit != other.unit:
            raise DenarUnitError(
                f"Несовместимые единицы: rate per {self.unit.value} * "
                f"qty in {other.unit.value}"
            )
        return self.money * other.value

    def format(self) -> str:
        """Строка вида ``"45,90 per kg"``."""
        return f"{self.money} per {self.unit.value}"

    def __str__(self) -> str:
        return self.format()


_QTY_RE = re.compile(r"^([+-]?\d+(?:[.,]\d+)?)\s+(\S+)$")


def parse_qty(text: str) -> Qty:
    """Разбирает ``"0,150 kg"`` / ``"10 portion"`` в ``Qty``."""
    if not isinstance(text, str):
        raise DenarTypeError(
            f"Qty.parse ожидает строку, получено {type(text).__name__}: {text!r}"
        )
    match = _QTY_RE.match(text.strip())
    if match is None:
        raise QtyFormatError(
            f"Некорректное количество {text!r}: ожидается число и единица, "
            f"например '0,150 kg'"
        )
    number, unit_text = match.groups()
    return Qty(Decimal(number.replace(",", ".")), Unit.parse(unit_text))


def require_portion(qty: Qty) -> Qty:
    """Проверяет, что количество выражено в порциях (для ``yield``)."""
    if not isinstance(qty, Qty):
        raise DenarTypeError(
            f"yield должен быть Qty в portion, получено {type(qty).__name__}: {qty!r}"
        )
    if qty.unit is not Unit.PORTION:
        raise DenarUnitError(
            f"yield должен быть в portion, получено qty in {qty.unit.value}: {qty}"
        )
    return qty

