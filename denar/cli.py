"""Единая команда ``denar``: импорт прайсов, отчёты, проверки, диагностика.

    denar import прайс.xlsx --source market3 --out market3.den [--skip-rows 1] [--ocr]
    denar report book.den [--source ID] [--dish D] [--excel FILE]
    denar report book.den --compare market market2 [--excel diff.xlsx]
    denar compare book.den market market2 [--dish D] [--excel FILE]
    denar check book.den [--source ID] [--dish D]
    denar doctor
    denar version

Без аргументов в окне консоли открывается русское меню; ``denar gui`` —
окно расчёта в браузере (его запускает ``Denar.cmd`` без аргументов);
``denar import`` без аргументов — мастер импорта прайса с вопросами.
``denar import`` и ``denar report`` передают свои аргументы в
``denar.import_prices`` / ``denar.report`` без изменений (все флаги и коды
возврата — там же).

Коды возврата: 0 — успех; 1 — ошибка; 2 — есть пропущенные строки (импорт)
или неизвестная команда.
"""

from __future__ import annotations

import argparse
import importlib.metadata
import platform
import re
import sys
from collections.abc import Callable
from pathlib import Path

from . import __version__, importers
from ._console import setup_console
from .evaluator import evaluate
from .import_prices import main as _import_main
from .money import DenarTypeError
from .parser import DenarSyntaxError, parse_file
from .provenance import DenarEvalError
from .report import DEFAULT_SOURCE_LABEL, main as _report_main
from .units import DenarUnitError

__all__ = [
    "SOURCE_ID_HINT",
    "USAGE",
    "build_doctor_lines",
    "main",
    "run_import_wizard",
    "run_menu",
]

#: Ошибки, которые CLI печатает в stderr и завершает с кодом 1.
_CLI_ERRORS = (
    DenarSyntaxError,
    DenarEvalError,
    DenarUnitError,
    DenarTypeError,
    OSError,
    UnicodeDecodeError,
)

#: Допустимый id источника (как в .den: буква/«_», далее буквы/цифры/«_»).
_SOURCE_ID_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")

#: Подсказка про имя источника (для мастера импорта).
SOURCE_ID_HINT = "латиницей, например market3: буквы, цифры и «_», начинается с буквы"

USAGE = f"""\
Denar {__version__} — калькуляция себестоимости и импорт прайсов.

Команды:
  denar import ФАЙЛ --source ID --out FILE.den [--skip-rows N] [--ocr]
      импорт прайса Excel (.xlsx), CSV или PDF (скан — с --ocr) в черновик .den;
      без аргументов — мастер импорта с вопросами; --help — все параметры
  denar report FILE.den [--source ID] [--dish D] [--excel FILE]
      текстовая калькуляция и Excel-отчёт (листы cost, trace, checks);
      --compare SRC_A SRC_B — сравнение двух источников цен (листы diff, checks)
  denar compare FILE.den SRC_A SRC_B [--dish D] [--excel FILE]
      сравнение себестоимости между двумя источниками (delta = B - A)
  denar check FILE.den [--source ID] [--dish D]
      проверить расчёт и условия check (код 0 — всё в порядке, 1 — есть провал)
  denar doctor
      диагностика: версия, модули (Excel/PDF/OCR), данные Tesseract
  denar gui [--no-browser] [--port N]
      окно расчёта в браузере: прайс, .den, «Рассчитать», Excel
      (его же запускает Denar.cmd без аргументов)
  denar version
      версия программы

Примеры:
  denar import examples/sample_price.xlsx --source market3 --out examples/market3.den --skip-rows 1
  denar report examples/borscht.den --compare market market2
  denar report examples/borscht.den --excel отчет.xlsx

Подсказки:
  * путь с пробелами берите в кавычки: denar report "Мои калькуляции/борщ.den"
  * без аргументов запустится меню (если открыто окно консоли)
  * диагностика окружения: denar doctor
"""


# --- denar doctor -----------------------------------------------------------


def _pkg_status(package: str, available: bool) -> str:
    """``openpyxl 3.1.5 — есть`` или ``openpyxl — нет``."""
    if not available:
        return f"{package} — нет"
    try:
        return f"{package} {importlib.metadata.version(package)} — есть"
    except importlib.metadata.PackageNotFoundError:
        return f"{package} — есть"


def build_doctor_lines() -> list[str]:
    """Строки диагностики окружения (``denar doctor`` и баг-репорты)."""
    lines = [
        f"Denar {__version__} — диагностика окружения",
        f"Python: {platform.python_version()} ({sys.executable})",
        f"Система: {platform.system()} {platform.release()}",
        "",
        "Excel (.xlsx, --excel):   "
        + _pkg_status("openpyxl", importers.HAS_OPENPYXL),
        "PDF с текстовым слоем:    "
        + _pkg_status("pdfplumber", importers.HAS_PDFPLUMBER),
        "OCR, рендер страниц PDF:  "
        + _pkg_status("pypdfium2", importers.HAS_PYPDFIUM2),
        "OCR, распознавание:       "
        + _pkg_status("tesserocr", importers.HAS_TESSEROCR),
    ]
    tessdata = importers.ocr_tessdata_dir()
    if tessdata is None:
        lines.append(
            "Данные Tesseract: не найдены "
            "(нужны rus.traineddata / eng.traineddata)"
        )
    else:
        langs = sorted(path.stem for path in tessdata.glob("*.traineddata"))
        lines.append(f"Данные Tesseract: {tessdata} ({', '.join(langs)})")
    if importers.ocr_available():
        try:
            lang = importers.resolve_ocr_lang(None, tessdata)
        except Exception:  # pragma: no cover - зависит от окружения
            lang = None
        lines.append(f"OCR: готов (языки по умолчанию: {lang})")
    else:
        lines.append(
            "OCR: недоступен — как включить, см. docs/IMPORT.md и docs/QUICKSTART.md"
        )
    return lines


def _cmd_doctor(rest: list[str]) -> int:
    """``denar doctor``: печатает диагностику окружения, код 0."""
    parser = argparse.ArgumentParser(
        prog="denar doctor",
        description="Диагностика окружения: модули Excel/PDF/OCR и данные Tesseract.",
    )
    parser.parse_args(rest)
    print("\n".join(build_doctor_lines()))
    return 0


# --- denar check ------------------------------------------------------------


def _cmd_check(rest: list[str]) -> int:
    """``denar check``: расчёт и условия ``check``; 0 — всё в порядке, 1 — нет."""
    parser = argparse.ArgumentParser(
        prog="denar check",
        description=(
            "Проверить расчёт .den и условия check: код 0 — всё в порядке "
            "(и расчёт, и check), 1 — ошибка или проваленная проверка."
        ),
    )
    parser.add_argument("path", help="файл .den")
    parser.add_argument(
        "--source", default=None, metavar="ID", help="id источника цен"
    )
    parser.add_argument(
        "--dish", default=None, help="блюдо (если в файле несколько rule)"
    )
    args = parser.parse_args(rest)
    try:
        program = parse_file(args.path)
        result = evaluate(
            program, source=args.source, dish=args.dish, raise_on_check=False
        )
    except _CLI_ERRORS as exc:
        print(f"Ошибка: {exc}", file=sys.stderr)
        return 1
    source_label = result.source_id or DEFAULT_SOURCE_LABEL
    lines = [
        f"Проверка: {args.path} (блюдо {result.dish})",
        f"Источник: {source_label}",
        f"Себестоимость порции: {result.cost_per_portion}, "
        f"партии: {result.cost_batch}",
    ]
    if not result.checks:
        lines.append("Условий check в файле нет — проверен только расчёт.")
        print("\n".join(lines))
        return 0
    failed = 0
    for check in result.checks:
        verdict = "OK" if check.ok else "FAIL"
        if not check.ok:
            failed += 1
        head = f"  [{verdict}] {check.dish} {check.op} {check.expected}"
        if check.message:
            head += f' — "{check.message}"'
        lines.append(head)
        lines.append(f"       факт: {check.actual}")
    lines.append(
        f"Проверок: {len(result.checks)}, "
        f"пройдено: {len(result.checks) - failed}, провалено: {failed}"
    )
    print("\n".join(lines))
    return 1 if failed else 0


# --- интерактив: мастер импорта и меню --------------------------------------


def _ask(prompt: str, input_fn: Callable[[str], str] | None) -> str | None:
    """Спрашивает строку; ``None`` — ввод прерван (Ctrl+C / Ctrl+D / конец)."""
    ask = input if input_fn is None else input_fn
    try:
        return ask(prompt)
    except (EOFError, KeyboardInterrupt):
        return None


def _clean_path(text: str) -> str:
    """Путь из ответа: без кавычек и пробелов (Drag & Drop добавляет кавычки)."""
    return text.strip().strip('"').strip("'").strip()


def run_import_wizard(
    input_fn: Callable[[str], str] | None = None,
    output_fn: Callable[[str], None] | None = None,
) -> int:
    """Мастер импорта прайса: вопросы по-русски → ``denar import``.

    ``input_fn``/``output_fn`` подменяются в тестах; по умолчанию — ``input``
    и ``print``. Возвращает код возврата импорта (0 / 2 / 1); при отмене
    (Ctrl+C, конец ввода) — 0.
    """
    say = print if output_fn is None else output_fn
    say("Мастер импорта прайса: ответьте на вопросы (Enter — значение по умолчанию).")
    raw = _ask(
        "Файл прайса (.xlsx, .csv, .txt, .tsv или .pdf; можно перетащить файл в окно): ",
        input_fn,
    )
    if raw is None:
        say("Отмена.")
        return 0
    price_path = Path(_clean_path(raw))
    if not _clean_path(raw) or not price_path.is_file():
        print(
            f"Ошибка: файл не найден: {_clean_path(raw) or '(пусто)'}",
            file=sys.stderr,
        )
        return 1
    source: str | None = None
    while source is None:
        raw = _ask(f"Имя источника ({SOURCE_ID_HINT}): ", input_fn)
        if raw is None:
            say("Отмена.")
            return 0
        candidate = raw.strip()
        if _SOURCE_ID_RE.match(candidate):
            source = candidate
        else:
            say(f"Ошибка: недопустимое имя источника {candidate!r}: {SOURCE_ID_HINT}")
    default_out = price_path.with_name(f"{price_path.stem}.den")
    raw = _ask(f"Куда сохранить .den [{default_out}]: ", input_fn)
    if raw is None:
        say("Отмена.")
        return 0
    out = _clean_path(raw) or str(default_out)
    skip_rows: int | None = None
    while skip_rows is None:
        raw = _ask("Сколько первых строк пропустить — шапка таблицы [1]: ", input_fn)
        if raw is None:
            say("Отмена.")
            return 0
        text = raw.strip()
        if text == "":
            skip_rows = 1
            continue
        try:
            value = int(text)
        except ValueError:
            say(f"Ошибка: нужно целое число, получено {text!r}")
            continue
        if value < 0:
            say("Ошибка: число строк не может быть отрицательным")
            continue
        skip_rows = value
    argv = [
        str(price_path),
        "--source",
        source,
        "--out",
        out,
        "--skip-rows",
        str(skip_rows),
    ]
    if price_path.suffix.lower() == ".pdf":
        raw = _ask(
            "PDF — скан (без текстового слоя)? Распознать OCR? [y/N]: ", input_fn
        )
        if raw is None:
            say("Отмена.")
            return 0
        if raw.strip().lower() in ("y", "yes", "д", "да"):
            argv.append("--ocr")
    return _import_main(argv, prog="denar import")


_MENU_TEXT = """\
Что сделать?
  1) Импортировать прайс поставщика (Excel, CSV, PDF, скан) в .den
  2) Отчёт по калькуляции .den (текст; при желании — Excel)
  3) Сравнить два прайса (источника цен)
  4) Проверить расчёт и условия check
  5) Диагностика окружения (doctor)
  0) Выход
"""


def _ask_existing(
    prompt: str,
    input_fn: Callable[[str], str] | None,
    output_fn: Callable[[str], None],
) -> str | None:
    """Спрашивает путь к существующему файлу; ``None`` — отмена или файла нет."""
    raw = _ask(prompt, input_fn)
    if raw is None:
        return None
    value = _clean_path(raw)
    if not value:
        return None
    if not Path(value).is_file():
        output_fn(f"Файл не найден: {value}")
        return None
    return value


def _menu_report(
    input_fn: Callable[[str], str] | None, output_fn: Callable[[str], None]
) -> int:
    """Пункт 2 меню: отчёт по .den (текст и, по желанию, Excel)."""
    path = _ask_existing(
        ".den файл калькуляции (можно перетащить файл в окно): ",
        input_fn,
        output_fn,
    )
    if path is None:
        output_fn("Отмена.")
        return 0
    raw = _ask("Excel-отчёт: файл .xlsx (Enter — только текст): ", input_fn)
    if raw is None:
        output_fn("Отмена.")
        return 0
    argv = [path]
    if _clean_path(raw):
        argv += ["--excel", _clean_path(raw)]
    return _report_main(argv, prog="denar report")


def _menu_compare(
    input_fn: Callable[[str], str] | None, output_fn: Callable[[str], None]
) -> int:
    """Пункт 3 меню: сравнение двух источников цен."""
    path = _ask_existing(".den файл с двумя источниками цен: ", input_fn, output_fn)
    if path is None:
        output_fn("Отмена.")
        return 0
    first = _ask("Первый источник (старый), например market: ", input_fn)
    if first is None:
        output_fn("Отмена.")
        return 0
    second = _ask("Второй источник (новый), например market2: ", input_fn)
    if second is None:
        output_fn("Отмена.")
        return 0
    if not _clean_path(first) or not _clean_path(second):
        output_fn("Нужны оба источника — сравнение отменено.")
        return 0
    argv = [path, "--compare", _clean_path(first), _clean_path(second)]
    return _report_main(argv, prog="denar compare")


def _menu_check(
    input_fn: Callable[[str], str] | None, output_fn: Callable[[str], None]
) -> int:
    """Пункт 4 меню: проверка расчёта и условий check."""
    path = _ask_existing(".den файл калькуляции: ", input_fn, output_fn)
    if path is None:
        output_fn("Отмена.")
        return 0
    raw = _ask("Источник цен (Enter — первая объявленная цена): ", input_fn)
    if raw is None:
        output_fn("Отмена.")
        return 0
    argv = [path]
    if _clean_path(raw):
        argv += ["--source", _clean_path(raw)]
    return _cmd_check(argv)


def run_menu(
    input_fn: Callable[[str], str] | None = None,
    output_fn: Callable[[str], None] | None = None,
) -> int:
    """Меню для запуска двойным щелчком (``Denar.cmd`` без аргументов)."""
    say = print if output_fn is None else output_fn
    while True:
        say(_MENU_TEXT)
        raw = _ask("Выберите пункт [0]: ", input_fn)
        if raw is None:
            return 0
        choice = raw.strip() or "0"
        if choice in ("0", "q", "exit", "выход"):
            return 0
        if choice == "1":
            run_import_wizard(input_fn, output_fn)
        elif choice == "2":
            _menu_report(input_fn, output_fn)
        elif choice == "3":
            _menu_compare(input_fn, output_fn)
        elif choice == "4":
            _menu_check(input_fn, output_fn)
        elif choice == "5":
            say("\n".join(build_doctor_lines()))
        else:
            say(f"Нет такого пункта: {choice!r} (введите цифру из меню)")


# --- диспетчер --------------------------------------------------------------


def _cmd_import(rest: list[str]) -> int:
    """``denar import``: без аргументов — мастер, иначе ``denar.import_prices``."""
    if not rest:
        return run_import_wizard()
    return _import_main(rest, prog="denar import")


def _cmd_report(rest: list[str]) -> int:
    """``denar report``: аргументы передаются в ``denar.report`` без изменений."""
    return _report_main(rest, prog="denar report")


def _cmd_compare(rest: list[str]) -> int:
    """``denar compare FILE SRC_A SRC_B`` — то же, что ``report --compare``."""
    parser = argparse.ArgumentParser(
        prog="denar compare",
        description=(
            "Сравнить себестоимость между двумя источниками цен: "
            "SRC_A (старый) -> SRC_B (новый), delta = B - A."
        ),
    )
    parser.add_argument("path", help="файл .den")
    parser.add_argument("src_a", metavar="SRC_A", help="старый источник цен")
    parser.add_argument("src_b", metavar="SRC_B", help="новый источник цен")
    parser.add_argument(
        "--dish", default=None, help="блюдо (если в файле несколько rule)"
    )
    parser.add_argument(
        "--excel", default=None, metavar="FILE", help="записать Excel-отчёт (diff)"
    )
    args = parser.parse_args(rest)
    argv = [args.path, "--compare", args.src_a, args.src_b]
    if args.dish:
        argv += ["--dish", args.dish]
    if args.excel:
        argv += ["--excel", args.excel]
    return _report_main(argv, prog="denar compare")


def _cmd_gui(rest: list[str]) -> int:
    """``denar gui``: окно расчёта в браузере (см. ``denar.gui``)."""
    from .gui import main as _gui_main

    return _gui_main(rest)


_COMMANDS = {
    "import": _cmd_import,
    "report": _cmd_report,
    "compare": _cmd_compare,
    "check": _cmd_check,
    "doctor": _cmd_doctor,
    "gui": _cmd_gui,
}


def _is_interactive() -> bool:
    """True, если stdin и stdout — окно консоли (можно задавать вопросы)."""
    try:
        return bool(
            sys.stdin is not None
            and sys.stdin.isatty()
            and sys.stdout is not None
            and sys.stdout.isatty()
        )
    except (AttributeError, ValueError):
        return False


def main(argv: list[str] | None = None) -> int:
    """Точка входа ``denar`` (и ``python -m denar``); коды 0 / 1 / 2."""
    setup_console()
    args = list(sys.argv[1:] if argv is None else argv)
    if not args:
        if _is_interactive():
            return run_menu()
        print(USAGE)
        return 0
    name, rest = args[0], args[1:]
    if name in ("-h", "--help", "help"):
        print(USAGE)
        return 0
    if name in ("-V", "--version", "version"):
        print(f"Denar {__version__}")
        return 0
    handler = _COMMANDS.get(name)
    if handler is None:
        print(
            f"Ошибка: неизвестная команда {name!r}: доступны "
            "import, report, compare, check, doctor, version, gui",
            file=sys.stderr,
        )
        print("Подсказка: denar --help — список команд и примеры", file=sys.stderr)
        return 2
    return handler(rest)
