"""Отчёт по результатам расчёта Denar: текст, Excel, сравнение источников и CLI.

API:
    format_text_report(result: EvaluationResult) -> str
    write_excel_report(result: EvaluationResult, path: str | Path) -> None
    format_compare_report(diff: DiffResult) -> str
    write_excel_compare_report(diff: DiffResult, path: str | Path) -> None
    main(argv: list[str] | None = None) -> int

CLI (код возврата 0 — успех, 1 — ошибка .den/вычисления/файла/аргументов; ошибка
печатается в stderr с номером строки)::

    python -m denar.report examples/borscht.den
    python -m denar.report examples/borscht.den --source market2
    python -m denar.report examples/borscht.den --excel borscht.xlsx
    python -m denar.report examples/borscht.den --dish borscht
    python -m denar.report examples/borscht.den --compare market market2
    python -m denar.report examples/borscht.den --compare market market2 --excel diff.xlsx

``--compare SRC_A SRC_B`` и ``--source`` взаимоисключающие: если заданы оба —
ошибка CLI и код возврата 1. Сравнение (diff) считает ``delta = B - A``.

openpyxl необязателен: текстовый отчёт работает всегда, Excel-выгрузка — только
при ``HAS_OPENPYXL=True`` (иначе writers объясняют, что установить).
"""

from __future__ import annotations

import argparse
import re
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

from ._console import setup_console
from .compare import DiffResult, compare_sources
from .evaluator import evaluate
from .money import Money
from .parser import DenarSyntaxError, parse_file
from .provenance import DenarEvalError, EvaluationResult, ItemCost, trace_item
from .units import DenarUnitError, Qty

try:  # openpyxl необязателен: нужен только для Excel-выгрузки
    import openpyxl
except ImportError:  # pragma: no cover - зависит от окружения
    openpyxl = None  # type: ignore[assignment]

__all__ = [
    "DEFAULT_SOURCE_LABEL",
    "HAS_OPENPYXL",
    "format_compare_report",
    "format_text_report",
    "main",
    "require_openpyxl",
    "write_excel_compare_report",
    "write_excel_report",
]

#: True, если openpyxl установлен и Excel-выгрузка доступна.
HAS_OPENPYXL: bool = openpyxl is not None

#: Текст в шапке отчёта, когда источник не выбран явно (первая объявленная цена).
DEFAULT_SOURCE_LABEL = "первая объявленная цена"

#: Шаг ``trace`` явного округления: ``round borscht 2: 112,88 → 112,88``.
_ROUND_STEP_RE = re.compile(r"^round \S+ (\d+): \S+ → (\S+)$")

#: Числовой формат денег в Excel: два знака после точки.
_MONEY_FORMAT = "0.00"


def require_openpyxl() -> Any:
    """Возвращает модуль openpyxl или понятно объясняет, чего не хватает."""
    if openpyxl is None:
        raise RuntimeError(
            "Excel-отчёт недоступен: не установлен openpyxl. "
            "Установите его в окружение проекта: python -m pip install openpyxl. "
            "Текстовый отчёт работает без openpyxl."
        )
    return openpyxl


# --- помощники форматирования -----------------------------------------------


def _decimal_text(value: Decimal) -> str:
    """``Decimal("10")`` -> ``"10"``, ``Decimal("0.005")`` -> ``"0,005"``."""
    return format(value, "f").replace(".", ",")


def _digits_label(digits: int) -> str:
    """``2`` -> ``"2 знака"``, ``1`` -> ``"1 знак"``, ``0`` -> ``"0 знаков"``."""
    if digits % 10 == 1 and digits % 100 != 11:
        word = "знак"
    elif digits % 10 in (2, 3, 4) and digits % 100 not in (12, 13, 14):
        word = "знака"
    else:
        word = "знаков"
    return f"{digits} {word}"


def _round_info(trace: list[str]) -> tuple[int, str] | None:
    """``(digits, итог после round)`` из ``trace`` либо ``None``, если round нет."""
    for step in trace:
        match = _ROUND_STEP_RE.match(step)
        if match is not None:
            return int(match.group(1)), match.group(2)
    return None


def _money_float(money: Money) -> float:
    """``Money(11288)`` -> ``112.88`` (число для Excel, не строка)."""
    return money.kopecks / 100


def _qty_float(qty: Qty) -> float:
    """``Qty(Decimal("0.150"), KG)`` -> ``0.15`` (число для Excel)."""
    return float(qty.value)


# --- текстовый отчёт --------------------------------------------------------


def _item_line(item: ItemCost, width: int) -> str:
    """Строка позиции: ``  beef  520,00 per kg × 0,150 kg = 78,00   (market)``."""
    return (
        f"  {item.item:<{width}} {item.price} × {item.norm}"
        f" = {item.cost}   ({item.source_id})"
    )


def _report_trace(
    result: EvaluationResult, round_info: tuple[int, str] | None
) -> list[str]:
    """Шаги раздела ``Trace:`` отчёта (нумерация добавляется при выводе)."""
    steps = [
        trace_item(item.item, item.price, item.norm, item.cost, item.source_id)
        for item in result.items
    ]
    steps.append(f"итог: {result.cost_per_portion}")
    if round_info is not None:
        digits, after = round_info
        steps.append(f"round {digits}: {after}")
    for check in result.checks:
        verdict = "OK" if check.ok else "FAIL"
        steps.append(f"check {check.op} {check.expected}: {verdict}")
    steps.append(
        f"партия: {result.cost_per_portion}"
        f" × {_decimal_text(result.yield_qty.value)} = {result.cost_batch}"
    )
    return steps


def format_text_report(result: EvaluationResult) -> str:
    """Текстовый отчёт: позиции, итог, проверки, ``Trace:`` с нумерацией шагов."""
    source_label = result.source_id or DEFAULT_SOURCE_LABEL
    width = max((len(item.item) for item in result.items), default=0)
    round_info = _round_info(result.trace)

    lines = [
        f"=== Себестоимость: {result.dish} ===",
        f"Источник: {source_label}",
        f"Выход: {result.yield_qty}",
        "",
        "Позиции:",
    ]
    for item in result.items:
        lines.append(_item_line(item, width))
    lines.append("-----")
    lines.append(f"Итого на порцию: {result.cost_per_portion}")
    if round_info is not None:
        digits, _after = round_info
        lines.append(f"round: {_digits_label(digits)} (half-up)")
    lines.append(f"Партия ({result.yield_qty}): {result.cost_batch}")
    lines.append("")
    lines.append("Проверки:")
    if not result.checks:
        lines.append("  (нет проверок)")
    for check in result.checks:
        verdict = "OK" if check.ok else "FAIL"
        head = f"  [{verdict}] {check.dish} {check.op} {check.expected}"
        if check.message:
            head += f' — "{check.message}"'
        lines.append(head)
        lines.append(f"       факт: {check.actual}")
    lines.append("")
    lines.append("Trace:")
    for number, step in enumerate(_report_trace(result, round_info), start=1):
        lines.append(f"  {number}. {step}")
    return "\n".join(lines) + "\n"


# --- Excel-отчёт (openpyxl) -------------------------------------------------

_COST_HEADER = ["item", "price", "unit", "norm", "unit", "cost", "source"]
_CHECKS_HEADER = ["dish", "op", "expected", "actual", "ok", "message"]


def write_excel_report(result: EvaluationResult, path: str | Path) -> None:
    """Пишет Excel-отчёт (openpyxl): листы ``cost``, ``trace``, ``checks``.

    Числа пишутся как числа (float рублей; ``round`` — int), деньги — с
    числовым форматом ``0.00``. Без openpyxl — ``RuntimeError`` с подсказкой
    ``pip install openpyxl``.
    """
    xl = require_openpyxl()
    workbook = xl.Workbook()

    cost_sheet = workbook.active
    cost_sheet.title = "cost"
    cost_sheet.append(_COST_HEADER)
    for item in result.items:
        cost_sheet.append(
            [
                item.item,
                _money_float(item.price.money),
                item.price.unit.value,
                _qty_float(item.norm),
                item.norm.unit.value,
                _money_float(item.cost),
                item.source_id,
            ]
        )
        row = cost_sheet.max_row
        cost_sheet.cell(row=row, column=2).number_format = _MONEY_FORMAT
        cost_sheet.cell(row=row, column=6).number_format = _MONEY_FORMAT

    row = cost_sheet.max_row + 2
    cost_sheet.cell(row=row, column=1, value="Итого на порцию")
    total_cell = cost_sheet.cell(
        row=row, column=2, value=_money_float(result.cost_per_portion)
    )
    total_cell.number_format = _MONEY_FORMAT
    row += 1
    cost_sheet.cell(row=row, column=1, value="Партия")
    batch_cell = cost_sheet.cell(
        row=row, column=2, value=_money_float(result.cost_batch)
    )
    batch_cell.number_format = _MONEY_FORMAT
    round_info = _round_info(result.trace)
    if round_info is not None:
        row += 1
        cost_sheet.cell(row=row, column=1, value="round")
        cost_sheet.cell(row=row, column=2, value=round_info[0])

    trace_sheet = workbook.create_sheet("trace")
    for step in result.trace:
        trace_sheet.append([step])

    checks_sheet = workbook.create_sheet("checks")
    checks_sheet.append(_CHECKS_HEADER)
    for check in result.checks:
        checks_sheet.append(
            [
                check.dish,
                check.op,
                _money_float(check.expected),
                _money_float(check.actual),
                check.ok,
                check.message or "",
            ]
        )
        row = checks_sheet.max_row
        checks_sheet.cell(row=row, column=3).number_format = _MONEY_FORMAT
        checks_sheet.cell(row=row, column=4).number_format = _MONEY_FORMAT

    workbook.save(str(path))


# --- отчёт сравнения источников (diff, шаг 7) -------------------------------


def _signed_delta(money: Money) -> str:
    """Дельта со знаком: ``Money(30)`` -> ``"+0,30"``, ``Money(-120)`` -> ``"-1,20"``,
    ``Money(0)`` -> ``"0,00"``."""
    if money.kopecks > 0:
        return f"+{money}"
    return str(money)


def format_compare_report(diff: DiffResult) -> str:
    """Текстовый отчёт сравнения источников: позиции, итоги, Δ, проверки.

    Числа выровнены по колонкам, дробная часть — через запятую, Δ — со знаком
    (``+6,10`` / ``-1,20`` / ``0,00``). Провалившийся ``check`` показывается
    как ``[FAIL]`` (и с сообщением, если оно задано у ``check``).
    """
    item_w = max((len(item.item) for item in diff.items), default=0)
    price_texts: list[str] = []
    cost_texts: list[str] = []
    delta_texts = [
        _signed_delta(diff.delta_total_per_portion),
        _signed_delta(diff.delta_total_batch),
    ]
    for item in diff.items:
        price_texts.append(str(item.price_a.money))
        price_texts.append(str(item.price_b.money))
        cost_texts.append(str(item.cost_a))
        cost_texts.append(str(item.cost_b))
        delta_texts.append(_signed_delta(item.delta_price))
        delta_texts.append(_signed_delta(item.delta_cost))
    price_w = max((len(text) for text in price_texts), default=0)
    cost_w = max((len(text) for text in cost_texts), default=0)
    delta_w = max(len(text) for text in delta_texts)
    total_w = max(
        len(str(money))
        for money in (diff.total_a, diff.total_b, diff.batch_a, diff.batch_b)
    )

    lines = [
        f"=== Сравнение: {diff.dish} ===",
        f"A: {diff.source_a}    B: {diff.source_b}",
        f"Изменённых позиций: {diff.changed_count} из {len(diff.items)}",
        "",
        "Позиции:",
    ]
    for item in diff.items:
        lines.append(
            f"  {item.item:<{item_w}}  "
            f"{str(item.price_a.money):>{price_w}} → "
            f"{str(item.price_b.money):>{price_w}}"
            f"   Δ {_signed_delta(item.delta_price):>{delta_w}}"
            f"   cost {str(item.cost_a):>{cost_w}} → {str(item.cost_b):>{cost_w}}"
            f"   Δ {_signed_delta(item.delta_cost):>{delta_w}}"
        )
    lines.append("-----")
    lines.append(
        f"Итого на порцию:  {str(diff.total_a):>{total_w}} → "
        f"{str(diff.total_b):>{total_w}}"
        f"   Δ {_signed_delta(diff.delta_total_per_portion):>{delta_w}}"
    )
    lines.append(
        f"Партия ({diff.yield_qty}): {str(diff.batch_a):>{total_w}} → "
        f"{str(diff.batch_b):>{total_w}}"
        f"   Δ {_signed_delta(diff.delta_total_batch):>{delta_w}}"
    )
    lines.append("")
    lines.append("Проверки:")
    source_w = max(len(diff.source_a), len(diff.source_b))
    has_checks = False
    for source_id, checks in (
        (diff.source_a, diff.checks_a),
        (diff.source_b, diff.checks_b),
    ):
        for check in checks:
            has_checks = True
            verdict = "OK" if check.ok else "FAIL"
            line = (
                f"  {source_id:<{source_w}}: [{verdict}] {check.op} "
                f"{check.expected} (факт {check.actual})"
            )
            if not check.ok and check.message:
                line += f' — "{check.message}"'
            lines.append(line)
    if not has_checks:
        lines.append("  (нет проверок)")
    return "\n".join(lines) + "\n"


# --- Excel-отчёт сравнения (листы ``diff`` и ``checks``) ---------------------

_DIFF_HEADER = [
    "item",
    "price_a",
    "price_b",
    "delta_price",
    "cost_a",
    "cost_b",
    "delta_cost",
    "changed",
]
_COMPARE_CHECKS_HEADER = [
    "source",
    "dish",
    "op",
    "expected",
    "actual",
    "ok",
    "message",
]


def write_excel_compare_report(diff: DiffResult, path: str | Path) -> None:
    """Пишет Excel-отчёт сравнения (openpyxl): листы ``diff`` и ``checks``.

    ``diff``: позиции с ценами/стоимостями A и B и дельтами (float рублей,
    формат ``0.00``); ниже строки «Итого на порцию» и «Партия» в колонках
    ``cost_a`` / ``cost_b`` / ``delta_cost``. ``checks``: по строке на ``check``
    для A и B (колонка ``source``). Без openpyxl — ``RuntimeError`` с подсказкой
    ``pip install openpyxl``.
    """
    xl = require_openpyxl()
    workbook = xl.Workbook()

    diff_sheet = workbook.active
    diff_sheet.title = "diff"
    diff_sheet.append(_DIFF_HEADER)
    for item in diff.items:
        diff_sheet.append(
            [
                item.item,
                _money_float(item.price_a.money),
                _money_float(item.price_b.money),
                _money_float(item.delta_price),
                _money_float(item.cost_a),
                _money_float(item.cost_b),
                _money_float(item.delta_cost),
                item.changed,
            ]
        )
        row = diff_sheet.max_row
        for column in (2, 3, 4, 5, 6, 7):
            diff_sheet.cell(row=row, column=column).number_format = _MONEY_FORMAT

    row = diff_sheet.max_row + 2
    summary_rows = (
        (
            "Итого на порцию",
            diff.total_a,
            diff.total_b,
            diff.delta_total_per_portion,
        ),
        ("Партия", diff.batch_a, diff.batch_b, diff.delta_total_batch),
    )
    for label, value_a, value_b, delta in summary_rows:
        diff_sheet.cell(row=row, column=1, value=label)
        for column, money in ((5, value_a), (6, value_b), (7, delta)):
            cell = diff_sheet.cell(
                row=row, column=column, value=_money_float(money)
            )
            cell.number_format = _MONEY_FORMAT
        row += 1

    checks_sheet = workbook.create_sheet("checks")
    checks_sheet.append(_COMPARE_CHECKS_HEADER)
    for source_id, checks in (
        (diff.source_a, diff.checks_a),
        (diff.source_b, diff.checks_b),
    ):
        for check in checks:
            checks_sheet.append(
                [
                    source_id,
                    check.dish,
                    check.op,
                    _money_float(check.expected),
                    _money_float(check.actual),
                    check.ok,
                    check.message or "",
                ]
            )
            row = checks_sheet.max_row
            checks_sheet.cell(row=row, column=4).number_format = _MONEY_FORMAT
            checks_sheet.cell(row=row, column=5).number_format = _MONEY_FORMAT

    workbook.save(str(path))


# --- CLI: python -m denar.report ---------------------------------------------

#: Ошибки, которые CLI печатает в stderr и завершает с кодом 1.
_CLI_ERRORS = (
    DenarSyntaxError,
    DenarEvalError,
    DenarUnitError,
    OSError,
    UnicodeDecodeError,
    RuntimeError,
)


def build_arg_parser(prog: str | None = None) -> argparse.ArgumentParser:
    """Аргументы CLI: ``path``, ``--source``/``--compare``, ``--dish``, ``--excel``.

    ``prog`` — имя программы в справке и ошибках; по умолчанию
    ``python -m denar.report`` (единая команда ``denar report`` передаёт своё).
    """
    parser = argparse.ArgumentParser(
        prog=prog or "python -m denar.report",
        description=(
            "Себестоимость .den: текстовый отчёт, сравнение источников и "
            "Excel-выгрузка."
        ),
    )
    parser.add_argument("path", help="файл .den")
    parser.add_argument(
        "--source",
        default=None,
        help="id источника цен (не вместе с --compare)",
    )
    parser.add_argument(
        "--compare",
        nargs=2,
        metavar=("SRC_A", "SRC_B"),
        default=None,
        help="сравнить два источника: SRC_A -> SRC_B (delta = B - A)",
    )
    parser.add_argument(
        "--dish", default=None, help="блюдо (если в файле несколько rule)"
    )
    parser.add_argument(
        "--excel", default=None, metavar="FILE", help="записать Excel-отчёт"
    )
    return parser


def _emit(text: str) -> None:
    """Пишет текст в stdout; если кодировка пайпа не вмещает символы отчёта
    (``×``, ``→``), переключает stdout на UTF-8."""
    try:
        sys.stdout.write(text)
    except UnicodeEncodeError:
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stdout.write(text)
    sys.stdout.flush()


def main(argv: list[str] | None = None, *, prog: str | None = None) -> int:
    """CLI: отчёт в stdout, ошибки в stderr; код возврата 0 (успех) / 1.

    Вызывается как ``python -m denar.report ...`` и как ``denar report ...``
    (единая команда передаёт ``prog="denar report"``).
    """
    setup_console()
    args = build_arg_parser(prog).parse_args(argv)
    if args.compare is not None and args.source is not None:
        print(
            "Ошибка: --compare и --source взаимоисключающие: выберите один режим",
            file=sys.stderr,
        )
        return 1
    try:
        program = parse_file(args.path)
        if args.compare is not None:
            diff = compare_sources(
                program, args.compare[0], args.compare[1], dish=args.dish
            )
            if args.excel:
                write_excel_compare_report(diff, args.excel)
            text = format_compare_report(diff)
        else:
            result = evaluate(program, source=args.source, dish=args.dish)
            if args.excel:
                write_excel_report(result, args.excel)
            text = format_text_report(result)
    except _CLI_ERRORS as exc:
        print(f"Ошибка: {exc}", file=sys.stderr)
        return 1
    _emit(text)
    if args.excel:
        _emit(f"Excel-отчёт записан: {args.excel}\n")
    return 0


if __name__ == "__main__":  # pragma: no cover - запуск как модуля
    sys.exit(main())
