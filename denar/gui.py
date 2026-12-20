"""Окно расчёта Denar для бухгалтера: локальная страница в браузере.

Почему браузер, а не Tkinter: в embeddable Python (портативный архив для
Windows) нет модуля ``_tkinter`` и библиотек Tcl/Tk — ``import tkinter`` там
падает с ``ModuleNotFoundError``. Локальный HTML-интерфейс работает на одной
стандартной библиотеке (``http.server``, ``json``, ``base64``, ``webbrowser``),
поэтому одинаково доступен в полном и облегчённом (``--lite``) архивах и не
требует ни одной внешней зависимости; при этом выглядит привычно для
пользователя (Chrome, Edge, Яндекс Браузер).

Устройство:

* сервер слушает **только** ``127.0.0.1`` и случайный свободный порт
  (``port=0``); после запуска браузер открывается на ``http://127.0.0.1:<порт>/``;
* страница (``PAGE_HTML``) — один файл без внешних ресурсов: выбор прайса
  (``.xlsx``/``.csv``/``.txt``/``.tsv``/``.pdf``, для скана — флажок OCR),
  выбор файла калькуляции — ``.den`` или обычный текст (``.txt`` и любой
  другой текстовый файл: расширение не проверяется, содержимое идёт в парсер),
  выбор блюда и источника цен (или сравнение двух источников), кнопка
  «Рассчитать», вывод текстового отчёта, кнопка «Скачать Excel» (через
  ``openpyxl``, если он есть), кнопка «Скачать .den» (обновлённый черновик) и
  «Выход» (останавливает сервер);
* файлы передаются в JSON (base64) и обрабатываются существующим API ядра:
  ``denar.importers`` (импорт прайса), ``denar.import_prices`` (merge в .den),
  ``denar.parser`` / ``denar.evaluator`` / ``denar.compare`` / ``denar.report``;
* ошибки (в том числе с номером строки ``Строка N: ...``) возвращаются как
  JSON ``{"ok": false, "error": "..."}`` — страница не закрывается, сообщение
  остаётся на экране;
* сервер завершается по кнопке «Выход» (``POST /api/quit``) или после
  ``idle_timeout`` секунд без обращений (по умолчанию 30 минут).

API модуля::

    create_server(port=0, idle_timeout=None, max_body=MAX_BODY_BYTES) -> GuiServer
    calculate(payload: dict) -> dict          # без HTTP: разбор, импорт, расчёт
    excel_report(payload: dict) -> (bytes, filename)
    inspect_den(text: str) -> dict            # блюда, источники, позиции .den
    serve(port=0, open_browser=True, idle_timeout=..., out=None) -> int
    self_test() -> int                        # проверка сервера без браузера
    main(argv=None) -> int                    # CLI ``denar gui``

CLI::

    denar gui [--no-browser] [--port N] [--idle-timeout SEC] [--self-test]
"""

from __future__ import annotations

import argparse
import base64
import binascii
import datetime
import json
import re
import sys
import tempfile
import threading
import time
import urllib.parse
import urllib.request
import webbrowser
from collections.abc import Callable
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from . import __version__
from ._console import setup_console
from ._gui_page import PAGE_TEMPLATE
from .compare import DiffResult, compare_sources
from .evaluator import evaluate
from .import_prices import format_import_summary, new_draft_update, plan_merge
from .importers import (
    PDF_NO_TEXT_REASON,
    PDF_OCR_EMPTY_REASON,
    DenarImportError,
    ImportResult,
    import_pdf,
    import_table,
)
from .money import DenarTypeError
from .parser import DenarSyntaxError, Program, parse
from .provenance import DenarEvalError, EvaluationResult
from .report import (
    HAS_OPENPYXL,
    format_compare_report,
    format_text_report,
    write_excel_compare_report,
    write_excel_report,
)
from .units import DenarUnitError

__all__ = [
    "DEFAULT_IDLE_TIMEOUT",
    "DRAIN_BODY_BYTES",
    "GUI_HOST",
    "MAX_BODY_BYTES",
    "PAGE_HTML",
    "GuiError",
    "GuiHandler",
    "GuiServer",
    "build_arg_parser",
    "calculate",
    "create_server",
    "excel_report",
    "inspect_den",
    "main",
    "self_test",
    "serve",
]

#: Адрес, на котором слушает локальный сервер (только петля, не сеть).
GUI_HOST = "127.0.0.1"

#: Через сколько секунд без обращений сервер закрывается сам (30 минут).
DEFAULT_IDLE_TIMEOUT = 1800

#: Максимальный размер тела запроса (base64-файлы прайса и .den) — 64 МБ.
MAX_BODY_BYTES = 64 * 1024 * 1024

#: Сколько байт тела отклонённого запроса (413/404) дочитать и отбросить перед
#: ответом: на Windows закрытие сокета с непрочитанными данными шлёт RST, и
#: клиент может не увидеть ответ. Ограничено, чтобы гигантский запрос не
#: читался целиком.
DRAIN_BODY_BYTES = 1024 * 1024

#: Страница окна расчёта (HTML с подставленной версией пакета).
PAGE_HTML: str = PAGE_TEMPLATE.replace("{{VERSION}}", __version__)

#: Расширения файла прайса, которые понимает импорт: таблицы (Excel, CSV и
#: текст с разделителями) и PDF.
PRICE_SUFFIXES = (".xlsx", ".xlsm", ".csv", ".txt", ".tsv", ".pdf")

#: Старый двоичный Excel: не читается openpyxl — подсказываем сохранить как .xlsx.
PRICE_OLD_XLS_SUFFIX = ".xls"

#: Допустимый id источника (как в .den: буква/«_», далее буквы/цифры/«_»).
_SOURCE_ID_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")

#: Подсказка про имя источника (та же, что в ``denar.cli.SOURCE_ID_HINT``).
SOURCE_ID_HINT = "латиницей, например market3: буквы, цифры и «_», начинается с буквы"

#: Мини-калькуляция для self-test, если рядом нет ``examples/borscht.den``.
MINI_DEN = (
    'source s "Проба" date "2026-01-15"\n'
    "price flour 45,90 per kg from s\n"
    "yield dish 10 portion\n"
    "norm dish flour 0,050 kg per portion\n"
    "rule dish = sum(flour)\n"
)

#: Итог мини-калькуляции (45,90 × 0,050 = 2,30).
MINI_DEN_TOTAL = "2,30"


class GuiError(ValueError):
    """Ошибка запроса к окну расчёта: текст показывается пользователю."""


#: Ошибки, которые окно показывает пользователю как есть (без трассировки).
USER_ERRORS = (
    GuiError,
    DenarImportError,
    DenarSyntaxError,
    DenarEvalError,
    DenarUnitError,
    DenarTypeError,
    OSError,
    UnicodeDecodeError,
    RuntimeError,
)


def _error_text(exc: BaseException) -> str:
    """Текст ошибки для страницы (у ``DenarSyntaxError``/``DenarEvalError`` — со строкой)."""
    return str(exc).strip() or type(exc).__name__


# --- разбор входных данных ---------------------------------------------------


def _parse_text(text: str) -> Program:
    """``parse`` с безопасным снятием BOM (файлы .den из Блокнота)."""
    if text.startswith("\ufeff"):
        text = text[1:]
    return parse(text)


def inspect_den(text: str) -> dict:
    """Блюда, источники и позиции файла .den (для списков на странице).

    Ошибка синтаксиса — ``DenarSyntaxError`` с номером строки.
    """
    if not isinstance(text, str):
        raise GuiError("inspect_den ожидает текст .den")
    program = _parse_text(text)
    return {
        "dishes": list(program.dishes),
        "sources": [source.id for source in program.sources],
        "items": list(program.items),
    }


def _decode_upload(entry: object, label: str) -> tuple[str, bytes]:
    """Достаёт ``(имя, байты)`` из ``{"name": ..., "b64": ...}``."""
    if not isinstance(entry, dict):
        raise GuiError(f"некорректные данные файла ({label})")
    name = entry.get("name")
    data = entry.get("b64")
    if not isinstance(name, str) or not name.strip():
        raise GuiError(f"не указано имя файла ({label})")
    if not isinstance(data, str) or not data:
        raise GuiError(f"не передано содержимое файла {name!r} ({label})")
    safe_name = Path(name.replace("\\", "/")).name.strip()
    if not safe_name:
        raise GuiError(f"некорректное имя файла ({label}): {name!r}")
    try:
        raw = base64.b64decode(data)
    except (binascii.Error, ValueError):
        raise GuiError(f"файл {safe_name}: повреждённые данные") from None
    if not raw:
        raise GuiError(f"файл {safe_name} пустой")
    return safe_name, raw


def _decode_den_text(raw: bytes, name: str) -> str:
    """Текст калькуляции из байтов (UTF-8, BOM допускается)."""
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        raise GuiError(
            f"файл {name} не в кодировке UTF-8: калькуляция (.den или .txt) "
            "должна быть текстовым файлом в UTF-8"
        ) from None


def _parse_skip_rows(value: object) -> int:
    """Число строк шапки таблицы: целое >= 0 (пусто — 0)."""
    if value is None or value == "":
        return 0
    if isinstance(value, bool):
        raise GuiError("число строк шапки должно быть целым числом (0, 1, 2…)")
    if isinstance(value, int):
        number = value
    else:
        text = str(value).strip()
        if not text:
            return 0
        try:
            number = int(text)
        except ValueError:
            raise GuiError(
                f"число строк шапки должно быть целым числом, получено {text!r}"
            ) from None
    if number < 0:
        raise GuiError("число строк шапки не может быть отрицательным")
    return number


# --- импорт прайса и расчёт --------------------------------------------------


def _resolve_source_id(payload: dict, program: Program | None) -> str:
    """Имя источника для импорта: из поля формы, иначе из .den (если он один)."""
    source_id = str(payload.get("source_id") or "").strip()
    if source_id:
        return source_id
    if program is not None and len(program.sources) == 1:
        return program.sources[0].id
    if program is not None and len(program.sources) > 1:
        known = ", ".join(source.id for source in program.sources)
        raise GuiError(
            "укажите имя источника цен (поле «Имя источника»): "
            f"в файле .den их несколько — {known}"
        )
    return "market"


PRICE_NOT_TABLE_HINT = (
    "не похож на таблицу: не удалось найти колонки «наименование», «цена» и "
    "«единица измерения». Нужна таблица — Excel .xlsx или текст с разделителями "
    "(; , или табуляция): в каждой строке товар, цена и единица (кг, г, л, мл, шт)"
)


def _import_price(
    price_name: str, price_bytes: bytes, payload: dict, program: Program | None
) -> tuple[ImportResult, str]:
    """Импортирует прайс (xlsx/csv/txt/tsv/pdf) и возвращает ``(результат, source_id)``.

    Файл из браузера пишется во временный каталог и обрабатывается тем же
    ``importers.import_table`` / ``importers.import_pdf``, что и в CLI.
    """
    suffix = Path(price_name).suffix.lower()
    if suffix == PRICE_OLD_XLS_SUFFIX:
        raise GuiError(
            f"прайс {price_name}: старый формат Excel .xls не поддерживается — "
            "откройте файл в Excel и сохраните как .xlsx или .csv"
        )
    if suffix not in PRICE_SUFFIXES:
        raise GuiError(
            "прайс: поддерживаются .xlsx, .csv, .txt, .tsv и .pdf, "
            f"получено: {price_name}"
        )
    use_ocr = bool(payload.get("ocr"))
    if use_ocr and suffix != ".pdf":
        raise GuiError("распознавание OCR применимо только к .pdf")
    source_id = _resolve_source_id(payload, program)
    if not _SOURCE_ID_RE.match(source_id):
        raise GuiError(f"недопустимое имя источника {source_id!r}: {SOURCE_ID_HINT}")
    skip_rows = _parse_skip_rows(payload.get("skip_rows"))
    date = datetime.date.today().isoformat()
    source_name = f"Прайс из {price_name}"
    with tempfile.TemporaryDirectory(prefix="denar-gui-") as tmp_dir:
        path = Path(tmp_dir) / price_name
        path.write_bytes(price_bytes)
        if suffix == ".pdf":
            result = import_pdf(
                path,
                source_id=source_id,
                source_name=source_name,
                date=date,
                skip_rows=skip_rows,
                ocr=use_ocr,
                ocr_lang=payload.get("ocr_lang") or None,
            )
        else:
            try:
                result = import_table(
                    path,
                    source_id=source_id,
                    source_name=source_name,
                    date=date,
                    skip_rows=skip_rows,
                )
            except DenarImportError as exc:
                if "не удалось определить колонку" in str(exc):
                    raise GuiError(
                        f"прайс {price_name} {PRICE_NOT_TABLE_HINT}"
                    ) from None
                raise
    if result.imported_count == 0 and result.skipped_count:
        reasons = {row.reason for row in result.skipped}
        if reasons == {PDF_NO_TEXT_REASON}:
            raise GuiError(
                "PDF без текстового слоя — это скан: отметьте "
                "«PDF — скан: распознать OCR» и нажмите «Рассчитать» ещё раз"
            )
        if reasons == {PDF_OCR_EMPTY_REASON}:
            raise GuiError("PDF: OCR не распознал текст ни на одной странице")
    return result, source_id


def _calculate(payload: dict, info: dict, *, want_excel: bool) -> dict:
    """Общая часть ``/api/calculate`` и ``/api/excel``: импорт, merge, расчёт."""
    if not isinstance(payload, dict):
        raise GuiError("некорректный запрос")
    den_entry = payload.get("den") or None
    price_entry = payload.get("price") or None

    den_name: str | None = None
    den_text: str | None = None
    program: Program | None = None
    if den_entry is not None:
        den_name, den_bytes = _decode_upload(den_entry, "калькуляция (.den или .txt)")
        # Расширение не проверяем: калькуляцию могли сохранить как .txt (или
        # вообще без расширения) — текст идёт в парсер, ошибка разбора покажет
        # номер строки.
        den_text = _decode_den_text(den_bytes, den_name)
        program = _parse_text(den_text)
        info["dishes"] = list(program.dishes)
        info["sources"] = [source.id for source in program.sources]
    if price_entry is None and den_text is None:
        raise GuiError("выберите файл прайса или файл калькуляции (.den или .txt)")

    import_summary: str | None = None
    warnings: list[str] = []
    new_den_text: str | None = den_text
    out_name: str | None = den_name
    used_source: str | None = None
    if price_entry is not None:
        price_name, price_bytes = _decode_upload(price_entry, "файл прайса")
        result, source_id = _import_price(price_name, price_bytes, payload, program)
        date = datetime.date.today().isoformat()
        source_name = f"Прайс из {price_name}"
        if den_text is not None and den_name is not None:
            update = plan_merge(
                den_text,
                result,
                source_id=source_id,
                source_name=source_name,
                date=date,
                mode="merge",
            )
            out_name = den_name
            created = False
        else:
            update = new_draft_update(
                result,
                source_id=source_id,
                source_name=source_name,
                date=date,
                source_file=price_name,
            )
            out_name = f"{Path(price_name).stem}.den"
            created = True
        new_den_text = update.text
        program = _parse_text(new_den_text)
        info["dishes"] = list(program.dishes)
        info["sources"] = [source.id for source in program.sources]
        import_summary = format_import_summary(
            result,
            update,
            source_file=price_name,
            out_path=out_name or "",
            source_id=source_id,
            source_name=source_name,
            date=date,
            created=created,
            dry_run=False,
            mode="merge",
        )
        used_source = source_id
        for warning in update.warnings:
            warnings.append(warning)
        if result.skipped_count:
            warnings.append(
                f"в прайсе пропущено строк: {result.skipped_count} — "
                "подробности в сводке импорта"
            )

    kind = "import"
    report_text: str | None = None
    note: str | None = None
    result_obj: EvaluationResult | None = None
    diff_obj: DiffResult | None = None
    dish_label: str | None = None
    compare_a = str(payload.get("compare_a") or "").strip()
    compare_b = str(payload.get("compare_b") or "").strip()
    if program is not None and program.rules:
        dish = str(payload.get("dish") or "").strip() or None
        failed = 0
        if compare_a or compare_b:
            if not (compare_a and compare_b):
                raise GuiError(
                    "для сравнения источников выберите оба: старый (A) и новый (B)"
                )
            diff_obj = compare_sources(program, compare_a, compare_b, dish=dish)
            report_text = format_compare_report(diff_obj)
            kind = "compare"
            dish_label = diff_obj.dish
            failed = sum(
                1
                for check in (*diff_obj.checks_a, *diff_obj.checks_b)
                if not check.ok
            )
        else:
            source = str(payload.get("source") or "").strip() or None
            result_obj = evaluate(
                program, source=source, dish=dish, raise_on_check=False
            )
            report_text = format_text_report(result_obj)
            kind = "report"
            dish_label = result_obj.dish
            failed = sum(1 for check in result_obj.checks if not check.ok)
        if failed:
            warnings.append(
                f"не пройдено проверок: {failed} — смотрите раздел «Проверки»"
            )
    elif price_entry is not None:
        note = (
            "черновик .den создан: в нём только цены. Чтобы получить калькуляцию, "
            "добавьте в .den блюдо (yield, norm, rule) или выберите существующий "
            "файл калькуляции"
        )
    else:
        raise GuiError(
            "в файле .den нет ни одного блюда (rule) — добавьте rule, norm и yield"
        )

    excel_name = "denar-report.xlsx"
    if kind == "compare":
        excel_name = f"{dish_label}-diff.xlsx"
    elif kind == "report":
        excel_name = f"{dish_label}.xlsx"

    response: dict = {
        "ok": True,
        "kind": kind,
        "report": report_text,
        "note": note,
        "import_summary": import_summary,
        "warnings": warnings,
        "dishes": info.get("dishes", []),
        "sources": info.get("sources", []),
        "source_id": used_source,
        "den_name": out_name if price_entry is not None else None,
        "den_changed": price_entry is not None,
        "den_text_b64": (
            base64.b64encode(new_den_text.encode("utf-8")).decode("ascii")
            if (price_entry is not None and new_den_text is not None)
            else None
        ),
        "excel_available": HAS_OPENPYXL,
        "excel_name": excel_name,
    }
    if want_excel:
        if not HAS_OPENPYXL:
            raise GuiError(
                "Excel-отчёт недоступен: не установлен openpyxl. "
                "Текстовый отчёт работает без него"
            )
        if result_obj is None and diff_obj is None:
            raise GuiError("Excel-отчёт доступен только для калькуляции (.den с блюдом)")
        with tempfile.TemporaryDirectory(prefix="denar-xlsx-") as tmp_dir:
            xlsx_path = Path(tmp_dir) / excel_name
            if diff_obj is not None:
                write_excel_compare_report(diff_obj, xlsx_path)
            else:
                write_excel_report(result_obj, xlsx_path)
            response["_excel"] = xlsx_path.read_bytes()
    return response


# --- публичный API (без HTTP) ------------------------------------------------


def calculate(payload: dict) -> dict:
    """Обрабатывает запрос окна расчёта и возвращает JSON-ответ (без исключений).

    Поля запроса: ``den`` и ``price`` (``{"name", "b64"}`` или ``None``),
    ``source_id``, ``skip_rows``, ``ocr``, ``ocr_lang``, ``dish``,
    ``source``, ``compare_a``, ``compare_b``. ``den`` — любой текстовый файл
    (``.den``, ``.txt`` и т. п., расширение не проверяется). Ошибки
    пользователя возвращаются как ``{"ok": False, "error": "..."}`` (у ошибок
    разбора калькуляции — с номером строки), списки ``dishes``/``sources``
    остаются заполненными.
    """
    info: dict = {}
    try:
        return _calculate(payload, info, want_excel=False)
    except USER_ERRORS as exc:
        return {
            "ok": False,
            "error": _error_text(exc),
            "dishes": info.get("dishes", []),
            "sources": info.get("sources", []),
            "excel_available": HAS_OPENPYXL,
        }


def excel_report(payload: dict) -> tuple[bytes, str]:
    """Excel-отчёт по тому же запросу: ``(байты .xlsx, имя файла)``.

    Ошибка пользователя — ``GuiError`` с понятным текстом.
    """
    info: dict = {}
    try:
        response = _calculate(payload, info, want_excel=True)
    except USER_ERRORS as exc:
        raise GuiError(_error_text(exc)) from None
    data = response.get("_excel")
    if not isinstance(data, bytes):
        raise GuiError("Excel-отчёт не сформирован")
    return data, str(response.get("excel_name") or "denar-report.xlsx")


def self_test() -> int:
    """Проверка серверной части без браузера: ``/``, ``/api/calculate``, ``/api/quit``.

    Запускается из сборки (``denar gui --self-test``) и в тестах: поднимает
    сервер на 127.0.0.1:0, считает пример ``examples/borscht.den`` (или
    мини-калькуляцию ``MINI_DEN``) и останавливает сервер кнопкой «Выход».
    Код возврата 0 — всё в порядке, 1 — ошибка (причина в stderr).
    """
    server = create_server(port=0)
    thread = threading.Thread(
        target=server.serve_forever,
        kwargs={"poll_interval": 0.1},
        name="denar-gui-selftest",
        daemon=True,
    )
    thread.start()
    base = f"http://{GUI_HOST}:{server.server_address[1]}"
    try:
        with urllib.request.urlopen(base + "/api/health", timeout=10) as response:
            health = json.loads(response.read().decode("utf-8"))
        if not health.get("ok"):
            raise RuntimeError("health: неожиданный ответ")
        with urllib.request.urlopen(base + "/", timeout=10) as response:
            page = response.read().decode("utf-8")
        if "Рассчитать" not in page:
            raise RuntimeError("страница без кнопки «Рассчитать»")
        sample = Path("examples") / "borscht.den"
        if sample.is_file():
            den_name = sample.name
            den_text = sample.read_text(encoding="utf-8")
            expected = "112,88"
        else:
            den_name, den_text, expected = "mini.den", MINI_DEN, MINI_DEN_TOTAL
        payload = {
            "den": {
                "name": den_name,
                "b64": base64.b64encode(den_text.encode("utf-8")).decode("ascii"),
            }
        }
        request = urllib.request.Request(
            base + "/api/calculate",
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(request, timeout=120) as response:
            data = json.loads(response.read().decode("utf-8"))
        if not data.get("ok"):
            raise RuntimeError(f"расчёт: {data.get('error')}")
        if expected not in (data.get("report") or ""):
            raise RuntimeError(f"в отчёте нет {expected}")
        quit_request = urllib.request.Request(
            base + "/api/quit",
            data=b"{}",
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(quit_request, timeout=10) as response:
            response.read()
        thread.join(timeout=10)
        if thread.is_alive():
            raise RuntimeError("сервер не остановился по /api/quit")
    except Exception as exc:  # noqa: BLE001 - self-test сообщает причину и код 1
        print(f"gui self-test: FAIL: {type(exc).__name__}: {exc}", file=sys.stderr)
        server.shutdown()
        server.server_close()
        return 1
    server.server_close()
    print("gui self-test: ok")
    return 0


# --- локальный HTTP-сервер ---------------------------------------------------


class _BodyError(Exception):
    """Ошибка чтения тела запроса: HTTP-код и текст для пользователя."""

    def __init__(self, status: int, message: str) -> None:
        super().__init__(message)
        self.status = status
        self.message = message


class GuiServer(ThreadingHTTPServer):
    """Локальный сервер окна Denar: слушает только 127.0.0.1."""

    daemon_threads = True
    allow_reuse_address = True

    def __init__(
        self,
        address: tuple[str, int],
        handler: type[BaseHTTPRequestHandler],
        *,
        idle_timeout: float | None = None,
        max_body: int = MAX_BODY_BYTES,
    ) -> None:
        super().__init__(address, handler)
        self.last_activity = time.monotonic()
        self.idle_timeout = idle_timeout
        self.max_body = max_body


def create_server(
    *, port: int = 0, idle_timeout: float | None = None, max_body: int = MAX_BODY_BYTES
) -> GuiServer:
    """Создаёт сервер на 127.0.0.1; ``port=0`` — любой свободный порт ОС."""
    if isinstance(port, bool) or not isinstance(port, int) or not 0 <= port <= 65535:
        raise ValueError(f"port: целое 0..65535, получено {port!r}")
    return GuiServer(
        (GUI_HOST, port), GuiHandler, idle_timeout=idle_timeout, max_body=max_body
    )


class GuiHandler(BaseHTTPRequestHandler):
    """Обработчики страницы и JSON API окна расчёта."""

    server_version = f"Denar/{__version__}"
    protocol_version = "HTTP/1.1"

    #: Сервер, которому принадлежит обработчик (задаёт ``http.server``).
    server: GuiServer

    def log_message(self, format: str, *args: object) -> None:  # noqa: A002
        """Тихий журнал: обычные запросы не засоряют консоль."""

    # --- ответы ---

    def _send_bytes(
        self,
        status: int,
        body: bytes,
        content_type: str,
        *,
        headers: dict[str, str] | None = None,
    ) -> None:
        self.close_connection = True
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Connection", "close")
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        for name, value in (headers or {}).items():
            self.send_header(name, value)
        self.end_headers()
        if body:
            self.wfile.write(body)

    def _send_json(self, status: int, data: dict) -> None:
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self._send_bytes(status, body, "application/json; charset=utf-8")

    def _read_json(self) -> dict:
        """Тело POST как JSON-объект; ошибки — ``_BodyError`` с HTTP-кодом."""
        raw_length = self.headers.get("Content-Length")
        if raw_length is None:
            raise _BodyError(411, "не указан Content-Length")
        try:
            length = int(raw_length)
        except ValueError:
            raise _BodyError(400, "некорректный Content-Length") from None
        if length < 0:
            raise _BodyError(400, "некорректный Content-Length")
        if length > self.server.max_body:
            self._drain_body(length)
            raise _BodyError(
                413,
                f"слишком большой запрос: {length} байт "
                f"(максимум {self.server.max_body})",
            )
        raw = self.rfile.read(length) if length else b"{}"
        try:
            data = json.loads(raw.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError):
            raise _BodyError(400, "тело запроса — не JSON") from None
        if not isinstance(data, dict):
            raise _BodyError(400, "ожидался JSON-объект")
        return data

    def _drain_body(self, length: int | None = None) -> None:
        """Дочитывает и отбрасывает тело запроса (не больше ``DRAIN_BODY_BYTES``).

        Вызывается перед ответом-ошибкой (413/404), когда тело не читалось:
        иначе закрытие сокета с непрочитанными данными на Windows шлёт RST, и
        клиент может не увидеть ответ. ``length`` — уже разобранный
        Content-Length; без него он берётся из заголовка.
        """
        if length is None:
            try:
                length = int(self.headers.get("Content-Length") or 0)
            except ValueError:
                return
        remaining = min(max(length, 0), DRAIN_BODY_BYTES)
        while remaining > 0:
            chunk = self.rfile.read(min(remaining, 65536))
            if not chunk:
                break
            remaining -= len(chunk)

    # --- GET ---

    def do_GET(self) -> None:  # noqa: N802 - имя метода задано http.server
        self.server.last_activity = time.monotonic()
        path = urllib.parse.urlsplit(self.path).path
        if path in ("/", "/index.html"):
            self._send_bytes(200, PAGE_HTML.encode("utf-8"), "text/html; charset=utf-8")
        elif path == "/favicon.ico":
            self._send_bytes(204, b"", "image/x-icon")
        elif path == "/api/health":
            self._send_json(200, {"ok": True, "app": "denar", "version": __version__})
        else:
            self._send_json(404, {"ok": False, "error": f"страница не найдена: {path}"})

    # --- POST ---

    def do_POST(self) -> None:  # noqa: N802 - имя метода задано http.server
        self.server.last_activity = time.monotonic()
        path = urllib.parse.urlsplit(self.path).path
        try:
            if path == "/api/inspect":
                self._post_inspect()
            elif path == "/api/calculate":
                self._send_json(200, calculate(self._read_json()))
            elif path == "/api/excel":
                self._post_excel()
            elif path == "/api/quit":
                self._post_quit()
            else:
                self._drain_body()
                self._send_json(404, {"ok": False, "error": f"неизвестный адрес: {path}"})
        except _BodyError as exc:
            self._send_json(exc.status, {"ok": False, "error": exc.message})
        except Exception as exc:  # noqa: BLE001 - окно не падает из-за одного запроса
            print(f"Ошибка GUI: {type(exc).__name__}: {exc}", file=sys.stderr)
            self._send_json(
                500,
                {"ok": False, "error": f"внутренняя ошибка: {type(exc).__name__}: {exc}"},
            )

    def _post_inspect(self) -> None:
        """``/api/inspect``: блюда и источники выбранной калькуляции (.den/.txt)."""
        payload = self._read_json()
        entry = payload.get("den") or None
        if entry is None:
            raise _BodyError(400, "не передан файл калькуляции (.den или .txt)")
        try:
            name, raw = _decode_upload(entry, "калькуляция (.den или .txt)")
            text = _decode_den_text(raw, name)
            data = inspect_den(text)
        except USER_ERRORS as exc:
            self._send_json(
                200,
                {"ok": False, "error": _error_text(exc), "dishes": [], "sources": []},
            )
            return
        self._send_json(200, {"ok": True, "name": name, **data})

    def _post_excel(self) -> None:
        """``/api/excel``: готовая книга .xlsx (или JSON с текстом ошибки)."""
        payload = self._read_json()
        try:
            data, name = excel_report(payload)
        except USER_ERRORS as exc:
            self._send_json(200, {"ok": False, "error": _error_text(exc)})
            return
        quoted = urllib.parse.quote(name)
        self._send_bytes(
            200,
            data,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": (
                    'attachment; filename="denar-report.xlsx"; '
                    f"filename*=UTF-8''{quoted}"
                )
            },
        )

    def _post_quit(self) -> None:
        """``/api/quit``: ответ пользователю, затем остановка сервера."""
        try:
            self._read_json()
        except _BodyError:
            pass
        self._send_json(200, {"ok": True})
        server = self.server
        threading.Thread(
            target=server.shutdown, name="denar-gui-shutdown", daemon=True
        ).start()


# --- запуск сервера и CLI ----------------------------------------------------


def _browser_fallback(url: str) -> None:
    """Браузер не открылся: показываем адрес окном Windows (pythonw без консоли)."""
    text = f"Браузер не открылся автоматически.\nОткройте вручную: {url}"
    if sys.platform == "win32":
        try:
            import ctypes

            ctypes.windll.user32.MessageBoxW(None, text, "Denar", 0x40)
            return
        except Exception:  # pragma: no cover - зависит от окружения
            pass
    print(text, file=sys.stderr)


def serve(
    *,
    port: int = 0,
    open_browser: bool = True,
    idle_timeout: float | None = DEFAULT_IDLE_TIMEOUT,
    out: Callable[[str], None] | None = None,
) -> int:
    """Запускает окно Denar и работает до «Выход», Ctrl+C или таймаута.

    ``port=0`` — любой свободный порт; сервер слушает только 127.0.0.1.
    ``idle_timeout`` — закрыться после стольких секунд без обращений
    (``None`` — не закрывать). ``out`` подменяется в тестах.
    """
    say = print if out is None else out
    server = create_server(port=port, idle_timeout=idle_timeout)
    url = f"http://{GUI_HOST}:{server.server_address[1]}/"
    say(f"Denar {__version__} — окно расчёта в браузере.")
    say(f"Адрес: {url}")
    say("Если страница не открылась — скопируйте адрес в браузер (Chrome, Edge, Яндекс).")
    say("Чтобы закрыть Denar, нажмите «Выход» на странице или закройте это окно (Ctrl+C).")
    if idle_timeout:
        minutes = max(1, int(idle_timeout // 60))
        say(f"Без обращений {minutes} мин — окно закроется само.")
    stop = threading.Event()

    def _watchdog() -> None:
        while not stop.wait(1.0):
            if idle_timeout and time.monotonic() - server.last_activity > idle_timeout:
                say(
                    f"Нет обращений {max(1, int(idle_timeout // 60))} мин — "
                    "закрываю окно Denar."
                )
                server.shutdown()
                return

    threading.Thread(target=_watchdog, name="denar-gui-watchdog", daemon=True).start()
    opened = False
    if open_browser:
        try:
            opened = bool(webbrowser.open(url))
        except Exception:  # pragma: no cover - зависит от окружения
            opened = False
        if not opened:
            _browser_fallback(url)
    try:
        server.serve_forever(poll_interval=0.2)
    except KeyboardInterrupt:  # pragma: no cover - интерактив
        say("Остановлено (Ctrl+C).")
    finally:
        stop.set()
        server.server_close()
    return 0


def build_arg_parser() -> argparse.ArgumentParser:
    """Аргументы ``denar gui``: ``--no-browser``, ``--port``, ``--idle-timeout``."""
    parser = argparse.ArgumentParser(
        prog="denar gui",
        description=(
            "Окно расчёта Denar в браузере: локальный сервер только на 127.0.0.1, "
            "файлы не покидают компьютер."
        ),
    )
    parser.add_argument(
        "--no-browser",
        action="store_true",
        help="не открывать браузер автоматически (адрес печатается в консоль)",
    )
    parser.add_argument(
        "--port",
        type=int,
        default=0,
        metavar="N",
        help="порт (по умолчанию — любой свободный)",
    )
    parser.add_argument(
        "--idle-timeout",
        type=int,
        default=DEFAULT_IDLE_TIMEOUT,
        metavar="SEC",
        help=(
            "закрыть окно после SEC секунд без обращений "
            "(0 — не закрывать; по умолчанию %(default)s)"
        ),
    )
    parser.add_argument(
        "--self-test",
        action="store_true",
        help="проверить серверную часть без браузера (для сборки и CI)",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    """CLI ``denar gui``: код 0 — нормальное завершение, 1 — ошибка запуска."""
    setup_console()
    args = build_arg_parser().parse_args(argv)
    if args.self_test:
        return self_test()
    try:
        return serve(
            port=args.port,
            open_browser=not args.no_browser,
            idle_timeout=float(args.idle_timeout) if args.idle_timeout > 0 else None,
        )
    except OSError as exc:
        print(f"Ошибка: не удалось открыть локальный порт: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":  # pragma: no cover - запуск как модуля
    sys.exit(main())
