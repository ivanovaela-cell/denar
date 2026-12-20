"""Парсер файлов .den.

``parse(text) -> Program`` / ``parse_file(path) -> Program``.

Одно утверждение на строку::

    source <id> "<name>" [date "<YYYY-MM-DD>"]
    price  <item> <money> per <unit> from <source>
    yield  <dish> <qty>
    norm   <dish> <item> <qty> per portion
    rule   <dish> = sum(<item>, <item>, ...)
    round  <dish> <digits>
    check  <dish> <op> <money> ["<message>"]
    alias  "<оригинал из прайса>" = <item>

``#`` начинает комментарий до конца строки (внутри кавычек — обычный символ),
пустые строки игнорируются. Ошибки синтаксиса и проверки этапа парсинга
(дубль item в ``sum(...)``, ``round`` вне 0..2, недопустимая операция ``check``,
``from`` на необъявленный выше ``source``, дубль оригинала ``alias``) —
``DenarSyntaxError`` с номером строки и столбцом.

``alias`` — словарь соответствий для импорта прайсов: оригинал из прайса ->
идентификатор ``item``. На вычисления (``evaluator``) не влияет и ``item`` не
объявляет.
"""

from __future__ import annotations

import datetime
import re
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path

from .money import DenarTypeError, Money, MoneyFormatError
from .units import DenarUnitError, Qty, Unit, require_portion

__all__ = [
    "CHECK_OPS",
    "Alias",
    "Check",
    "DenarSyntaxError",
    "Norm",
    "Price",
    "Program",
    "Round",
    "Rule",
    "Source",
    "Statement",
    "Token",
    "Yield",
    "parse",
    "parse_file",
    "tokenize_line",
]

#: Допустимые операции сравнения для ``check``.
CHECK_OPS: tuple[str, ...] = ("<", "<=", ">", ">=", "==", "!=")


class DenarSyntaxError(ValueError):
    """Ошибка синтаксиса или валидации .den с номером строки."""

    def __init__(self, message: str, line: int, column: int | None = None) -> None:
        self.message = message
        self.line = line
        self.column = column
        if column is None:
            location = f"Строка {line}"
        else:
            location = f"Строка {line}, столбец {column}"
        super().__init__(f"{location}: {message}")


# --- AST ------------------------------------------------------------------


@dataclass(frozen=True)
class Source:
    """``source <id> "<name>" [date "<YYYY-MM-DD>"]``."""

    id: str
    title: str
    date: str | None
    line: int


@dataclass(frozen=True)
class Alias:
    """``alias "<оригинал из прайса>" = <item>`` — словарь для импорта прайсов.

    ``original`` — наименование из прайса (без пробелов по краям), ``slug`` —
    идентификатор ``item`` в .den. На вычисления не влияет.
    """

    original: str
    slug: str
    line: int


@dataclass(frozen=True)
class Price:
    """``price <item> <money> per <unit> from <source>``."""

    item: str
    money: Money
    unit: Unit
    source: str
    line: int


@dataclass(frozen=True)
class Yield:
    """``yield <dish> <qty>`` (qty — всегда в ``portion``)."""

    dish: str
    qty: Qty
    line: int


@dataclass(frozen=True)
class Norm:
    """``norm <dish> <item> <qty> per portion``."""

    dish: str
    item: str
    qty: Qty
    line: int


@dataclass(frozen=True)
class Rule:
    """``rule <dish> = sum(<item>, <item>, ...)``."""

    dish: str
    items: tuple[str, ...]
    line: int


@dataclass(frozen=True)
class Round:
    """``round <dish> <digits>`` (digits 0..2)."""

    dish: str
    digits: int
    line: int


@dataclass(frozen=True)
class Check:
    """``check <dish> <op> <money> ["<message>"]``."""

    dish: str
    op: str
    money: Money
    message: str | None
    line: int


Statement = Alias | Source | Price | Yield | Norm | Rule | Round | Check


@dataclass(frozen=True)
class Program:
    """Разобранный .den-файл."""

    sources: tuple[Source, ...]
    prices: tuple[Price, ...]
    yields: tuple[Yield, ...]
    norms: tuple[Norm, ...]
    rules: tuple[Rule, ...]
    rounds: tuple[Round, ...]
    checks: tuple[Check, ...]
    statements: tuple[Statement, ...]
    aliases: tuple[Alias, ...] = ()

    @property
    def items(self) -> tuple[str, ...]:
        """Уникальные item в порядке первого появления (prices, затем norms)."""
        seen: dict[str, None] = {}
        for stmt in self.prices:
            seen.setdefault(stmt.item, None)
        for stmt in self.norms:
            seen.setdefault(stmt.item, None)
        return tuple(seen)

    @property
    def dishes(self) -> tuple[str, ...]:
        """Уникальные блюда в порядке первого появления."""
        seen: dict[str, None] = {}
        for collection in (
            self.yields,
            self.norms,
            self.rules,
            self.rounds,
            self.checks,
        ):
            for stmt in collection:
                seen.setdefault(stmt.dish, None)
        return tuple(seen)

    @property
    def sources_by_id(self) -> dict[str, Source]:
        """Источники по идентификатору."""
        return {source.id: source for source in self.sources}

    @property
    def aliases_by_original(self) -> dict[str, str]:
        """Словарь импорта: оригинал из прайса -> идентификатор ``item``."""
        return {alias.original: alias.slug for alias in self.aliases}


# --- лексер ---------------------------------------------------------------


@dataclass(frozen=True)
class Token:
    """Лексема строки .den."""

    kind: str
    text: str
    column: int


_TOKEN_RE = re.compile(
    r"""
      (?P<SPACE>\s+)
    | (?P<STRING>"[^"]*")
    | (?P<NUMBER>[+-]?\d+(?:[.,]\d+)?)
    | (?P<IDENT>[^\W\d]\w*)
    | (?P<OP><=|>=|==|!=|<|>|=)
    | (?P<LPAREN>\()
    | (?P<RPAREN>\))
    | (?P<COMMA>,)
    | (?P<COMMENT>\#.*)
    | (?P<MISMATCH>.)
    """,
    re.VERBOSE | re.UNICODE,
)


def tokenize_line(raw: str, line: int) -> list[Token]:
    """Лексемы одной строки (без комментария); ошибка — ``DenarSyntaxError``."""
    tokens: list[Token] = []
    for match in _TOKEN_RE.finditer(raw):
        kind = match.lastgroup
        text = match.group()
        if kind == "SPACE":
            continue
        if kind == "COMMENT":
            break
        if kind == "MISMATCH":
            if text == '"':
                message = "незакрытая кавычка: строка должна заканчиваться символом '\"'"
            else:
                message = f"недопустимый символ {text!r}"
            raise DenarSyntaxError(message, line, match.start() + 1)
        tokens.append(Token(kind=kind, text=text, column=match.start() + 1))
    return tokens


class _Cursor:
    """Курсор по лексемам одной строки."""

    def __init__(self, tokens: list[Token], line: int, raw: str) -> None:
        self._tokens = tokens
        self._line = line
        self._raw = raw
        self._pos = 0

    @property
    def line(self) -> int:
        return self._line

    def error(self, message: str, column: int) -> DenarSyntaxError:
        return DenarSyntaxError(message, self._line, column)

    def peek(self) -> Token | None:
        return self._tokens[self._pos] if self._pos < len(self._tokens) else None

    def advance(self) -> Token | None:
        token = self.peek()
        if token is not None:
            self._pos += 1
        return token

    def end_column(self) -> int:
        return len(self._raw.rstrip("\r\n")) + 1

    def describe(self, token: Token | None) -> str:
        if token is None:
            return "конец строки"
        return repr(token.text)

    def _unexpected(self, expected: str) -> DenarSyntaxError:
        token = self.peek()
        column = token.column if token is not None else self.end_column()
        return self.error(
            f"ожидается {expected}, получено {self.describe(token)}", column
        )

    def expect_kind(self, kind: str, expected: str) -> Token:
        token = self.peek()
        if token is None or token.kind != kind:
            raise self._unexpected(expected)
        self._pos += 1
        return token

    def expect_ident(self, expected: str = "идентификатор") -> Token:
        return self.expect_kind("IDENT", expected)

    def expect_number(self, expected: str = "число") -> Token:
        return self.expect_kind("NUMBER", expected)

    def expect_string(self, expected: str = "строка в кавычках") -> str:
        token = self.expect_kind("STRING", expected)
        return token.text[1:-1]

    def expect_keyword(self, word: str, label: str | None = None) -> Token:
        expected = label if label is not None else repr(word)
        token = self.peek()
        if token is None or token.kind != "IDENT" or token.text != word:
            raise self._unexpected(expected)
        self._pos += 1
        return token

    def expect_end(self) -> None:
        token = self.peek()
        if token is not None:
            raise self.error(
                f"лишний текст в конце строки: {self.describe(token)}", token.column
            )


# --- разбор ---------------------------------------------------------------

_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_INT_RE = re.compile(r"^[+-]?\d+$")


def _parse_money_token(token: Token, cur: _Cursor) -> Money:
    try:
        return Money.parse(token.text)
    except MoneyFormatError as exc:
        raise cur.error(str(exc), token.column) from None


def _parse_unit_token(token: Token, cur: _Cursor) -> Unit:
    try:
        return Unit.parse(token.text)
    except DenarUnitError as exc:
        raise cur.error(str(exc), token.column) from None


def _validate_date(text: str, cur: _Cursor, column: int) -> str:
    if not _DATE_RE.match(text):
        raise cur.error(f"некорректная дата {text!r}: ожидается YYYY-MM-DD", column)
    try:
        datetime.date.fromisoformat(text)
    except ValueError:
        raise cur.error(
            f"некорректная дата {text!r}: такого дня нет в календаре", column
        ) from None
    return text


class _Parser:
    """Однопроходный построчный разбор .den с валидацией."""

    def __init__(self) -> None:
        self.sources: list[Source] = []
        self._source_by_id: dict[str, Source] = {}
        self.prices: list[Price] = []
        self.yields: list[Yield] = []
        self._yield_lines: dict[str, int] = {}
        self.norms: list[Norm] = []
        self._norm_lines: dict[tuple[str, str], int] = {}
        self.rules: list[Rule] = []
        self._rule_lines: dict[str, int] = {}
        self.rounds: list[Round] = []
        self._round_lines: dict[str, int] = {}
        self.checks: list[Check] = []
        self.aliases: list[Alias] = []
        self._alias_lines: dict[str, int] = {}
        self.statements: list[Statement] = []

    def parse_text(self, text: str) -> Program:
        if text.startswith("\ufeff"):
            text = text[1:]
        for lineno, raw in enumerate(text.splitlines(), start=1):
            tokens = tokenize_line(raw, lineno)
            if not tokens:
                continue
            cur = _Cursor(tokens, lineno, raw)
            self.statements.append(self._parse_statement(cur))
        return Program(
            sources=tuple(self.sources),
            prices=tuple(self.prices),
            yields=tuple(self.yields),
            norms=tuple(self.norms),
            rules=tuple(self.rules),
            rounds=tuple(self.rounds),
            checks=tuple(self.checks),
            statements=tuple(self.statements),
            aliases=tuple(self.aliases),
        )

    # --- утверждения ------------------------------------------------------

    def _parse_statement(self, cur: _Cursor) -> Statement:
        token = cur.peek()
        assert token is not None
        if token.kind != "IDENT":
            raise cur.error(
                "ожидается ключевое слово утверждения (source, price, yield, norm, "
                f"rule, round, check, alias), получено {cur.describe(token)}",
                token.column,
            )
        keyword = token.text
        handlers = {
            "source": self._parse_source,
            "price": self._parse_price,
            "yield": self._parse_yield,
            "norm": self._parse_norm,
            "rule": self._parse_rule,
            "round": self._parse_round,
            "check": self._parse_check,
            "alias": self._parse_alias,
        }
        handler = handlers.get(keyword)
        if handler is None:
            raise cur.error(
                f"неизвестное утверждение {keyword!r}: ожидается source, price, "
                "yield, norm, rule, round, check или alias",
                token.column,
            )
        cur.advance()
        statement = handler(cur)
        cur.expect_end()
        return statement

    def _parse_source(self, cur: _Cursor) -> Source:
        id_token = cur.expect_ident("идентификатор source")
        title = cur.expect_string("название source в кавычках")
        date_value: str | None = None
        next_token = cur.peek()
        if (
            next_token is not None
            and next_token.kind == "IDENT"
            and next_token.text == "date"
        ):
            cur.advance()
            date_token = cur.expect_kind(
                "STRING", "дата source в кавычках (YYYY-MM-DD)"
            )
            date_value = _validate_date(date_token.text[1:-1], cur, date_token.column)
        previous = self._source_by_id.get(id_token.text)
        if previous is not None:
            raise cur.error(
                f"source {id_token.text!r} уже объявлен в строке {previous.line}",
                id_token.column,
            )
        statement = Source(
            id=id_token.text, title=title, date=date_value, line=cur.line
        )
        self._source_by_id[statement.id] = statement
        self.sources.append(statement)
        return statement

    def _parse_alias(self, cur: _Cursor) -> Alias:
        original_token = cur.expect_kind(
            "STRING", "оригинал из прайса в кавычках"
        )
        original = original_token.text[1:-1].strip()
        if not original:
            raise cur.error(
                "пустой оригинал alias: нужна непустая строка в кавычках "
                '(например, alias "Мука в/с" = flour)',
                original_token.column,
            )
        eq_token = cur.expect_kind("OP", "'='")
        if eq_token.text != "=":
            raise cur.error(
                f"ожидается '=' после оригинала alias, получено {eq_token.text!r}",
                eq_token.column,
            )
        slug_token = cur.expect_ident("идентификатор item (slug) после '='")
        previous = self._alias_lines.get(original)
        if previous is not None:
            raise cur.error(
                f"alias для {original!r} уже объявлен в строке {previous}",
                original_token.column,
            )
        self._alias_lines[original] = cur.line
        statement = Alias(original=original, slug=slug_token.text, line=cur.line)
        self.aliases.append(statement)
        return statement

    def _parse_price(self, cur: _Cursor) -> Price:
        item_token = cur.expect_ident("идентификатор item")
        money_token = cur.expect_number("цена (Money), например 100,55")
        money = _parse_money_token(money_token, cur)
        cur.expect_keyword("per")
        unit_token = cur.expect_ident("единица измерения (kg, l, pcs, portion)")
        unit = _parse_unit_token(unit_token, cur)
        cur.expect_keyword("from")
        source_token = cur.expect_ident("идентификатор source после from")
        if source_token.text not in self._source_by_id:
            raise cur.error(
                f"source {source_token.text!r} не объявлен: source должен быть "
                "объявлен выше строки price",
                source_token.column,
            )
        statement = Price(
            item=item_token.text,
            money=money,
            unit=unit,
            source=source_token.text,
            line=cur.line,
        )
        self.prices.append(statement)
        return statement

    def _parse_qty(self, cur: _Cursor) -> tuple[Qty, Token]:
        number_token = cur.expect_number("число количества")
        unit_token = cur.expect_kind("IDENT", "единица измерения (kg, l, pcs, portion)")
        try:
            unit = Unit.parse(unit_token.text)
        except DenarUnitError as exc:
            raise cur.error(str(exc), unit_token.column) from None
        value = Decimal(number_token.text.replace(",", "."))
        return Qty(value, unit), unit_token

    def _parse_yield(self, cur: _Cursor) -> Yield:
        dish_token = cur.expect_ident("идентификатор блюда")
        qty, unit_token = self._parse_qty(cur)
        try:
            require_portion(qty)
        except DenarUnitError as exc:
            raise cur.error(str(exc), unit_token.column) from None
        previous = self._yield_lines.get(dish_token.text)
        if previous is not None:
            raise cur.error(
                f"yield для блюда {dish_token.text!r} уже объявлен в строке {previous}",
                dish_token.column,
            )
        self._yield_lines[dish_token.text] = cur.line
        statement = Yield(dish=dish_token.text, qty=qty, line=cur.line)
        self.yields.append(statement)
        return statement

    def _parse_norm(self, cur: _Cursor) -> Norm:
        dish_token = cur.expect_ident("идентификатор блюда")
        item_token = cur.expect_ident("идентификатор item")
        qty, _ = self._parse_qty(cur)
        cur.expect_keyword("per")
        cur.expect_keyword("portion")
        key = (dish_token.text, item_token.text)
        previous = self._norm_lines.get(key)
        if previous is not None:
            raise cur.error(
                f"norm блюда {dish_token.text!r} для item {item_token.text!r} "
                f"уже задан в строке {previous}",
                dish_token.column,
            )
        self._norm_lines[key] = cur.line
        statement = Norm(
            dish=dish_token.text, item=item_token.text, qty=qty, line=cur.line
        )
        self.norms.append(statement)
        return statement

    def _parse_rule(self, cur: _Cursor) -> Rule:
        dish_token = cur.expect_ident("идентификатор блюда")
        eq_token = cur.expect_kind("OP", "'='")
        if eq_token.text != "=":
            raise cur.error(
                f"ожидается '=' после имени блюда, получено {eq_token.text!r}",
                eq_token.column,
            )
        cur.expect_keyword("sum")
        cur.expect_kind("LPAREN", "'(' после sum")
        opening = cur.peek()
        if opening is not None and opening.kind == "RPAREN":
            raise cur.error("sum(...) требует хотя бы один item", opening.column)
        items: list[str] = []
        seen: dict[str, int] = {}
        while True:
            item_token = cur.expect_ident("идентификатор item в sum(...)")
            if item_token.text in seen:
                raise cur.error(
                    f"item {item_token.text!r} повторяется в sum(...) "
                    f"(впервые указан в столбце {seen[item_token.text]})",
                    item_token.column,
                )
            seen[item_token.text] = item_token.column
            items.append(item_token.text)
            next_token = cur.peek()
            if next_token is None:
                raise cur.error("ожидается ',' или ')' в sum(...)", cur.end_column())
            if next_token.kind == "COMMA":
                cur.advance()
                continue
            if next_token.kind == "RPAREN":
                cur.advance()
                break
            raise cur.error(
                f"ожидается ',' или ')' в sum(...), получено {cur.describe(next_token)}",
                next_token.column,
            )
        previous = self._rule_lines.get(dish_token.text)
        if previous is not None:
            raise cur.error(
                f"rule для блюда {dish_token.text!r} уже задан в строке {previous}",
                dish_token.column,
            )
        self._rule_lines[dish_token.text] = cur.line
        statement = Rule(dish=dish_token.text, items=tuple(items), line=cur.line)
        self.rules.append(statement)
        return statement

    def _parse_round(self, cur: _Cursor) -> Round:
        dish_token = cur.expect_ident("идентификатор блюда")
        digits_token = cur.expect_number("число знаков округления (целое 0..2)")
        if not _INT_RE.match(digits_token.text):
            raise cur.error(
                "число знаков округления должно быть целым 0..2, "
                f"получено {digits_token.text!r}",
                digits_token.column,
            )
        digits = int(digits_token.text)
        if not 0 <= digits <= 2:
            raise cur.error(
                f"число знаков округления должно быть 0..2, получено {digits}",
                digits_token.column,
            )
        previous = self._round_lines.get(dish_token.text)
        if previous is not None:
            raise cur.error(
                f"round для блюда {dish_token.text!r} уже задан в строке {previous}",
                dish_token.column,
            )
        self._round_lines[dish_token.text] = cur.line
        statement = Round(dish=dish_token.text, digits=digits, line=cur.line)
        self.rounds.append(statement)
        return statement

    def _parse_check(self, cur: _Cursor) -> Check:
        dish_token = cur.expect_ident("идентификатор блюда")
        op_token = cur.expect_kind("OP", "операция сравнения (<, <=, >, >=, ==, !=)")
        if op_token.text not in CHECK_OPS:
            raise cur.error(
                f"недопустимая операция check {op_token.text!r}: допустимы "
                "<, <=, >, >=, ==, !=",
                op_token.column,
            )
        money_token = cur.expect_number("денежное значение (Money), например 130,00")
        money = _parse_money_token(money_token, cur)
        message: str | None = None
        next_token = cur.peek()
        if next_token is not None and next_token.kind == "STRING":
            cur.advance()
            message = next_token.text[1:-1]
        statement = Check(
            dish=dish_token.text,
            op=op_token.text,
            money=money,
            message=message,
            line=cur.line,
        )
        self.checks.append(statement)
        return statement


# --- публичный API --------------------------------------------------------


def parse(text: str) -> Program:
    """Разбирает текст .den в ``Program``."""
    if not isinstance(text, str):
        raise DenarTypeError(
            f"parse ожидает str, получено {type(text).__name__}: {text!r}"
        )
    return _Parser().parse_text(text)


def parse_file(path: str | Path) -> Program:
    """Читает файл .den (UTF-8, допускается BOM) и разбирает в ``Program``."""
    file_path = Path(path)
    return parse(file_path.read_text(encoding="utf-8-sig"))

