"""Импорт прайсов из Excel/CSV/PDF в модель для черновика .den (шаги 8-11).

``import_table(path, *, source_id, source_name=None, date=None, sheet=None,
item_col=None, price_col=None, unit_col=None, skip_rows=0,
aliases=None) -> ImportResult``.

``import_pdf(path, *, source_id, source_name=None, date=None, item_col=None,
price_col=None, unit_col=None, skip_rows=0, aliases=None, ocr=False,
ocr_lang=None, ocr_dpi=300, ocr_engine=None) -> ImportResult`` (шаг 10 — PDF
с текстовым слоем; шаг 11 — OCR страниц-сканов).

Форматы: ``.csv``, ``.txt`` и ``.tsv`` (разделитель ``,``, ``;`` или табуляция
— по первой строке; кодировки UTF-8/BOM/cp1251), ``.xlsx`` (openpyxl; если не
установлен — ``DenarImportError`` с подсказкой установить) и ``.pdf``
(pdfplumber; если не установлен — ``DenarImportError`` с подсказкой).

PDF (шаг 10): ``page.extract_text()`` должен дать не меньше
``PDF_MIN_TEXT_CHARS`` (50) символов на страницу; страница короче считается
сканом: без OCR она возвращается как ``SkippedRow`` с причиной
``PDF_NO_TEXT_REASON`` («PDF без текстового слоя (нужен OCR)»), ``row_no`` —
номер страницы. С ``ocr=True`` (шаг 11) такая страница рендерится в картинку
(pypdfium2, ``OCR_DPI`` = 300 точек/дюйм) и распознаётся Tesseract (tesserocr;
данные — ``rus.traineddata``/``eng.traineddata``, см. ``ocr_tessdata_dir``):
слова с координатами собираются в строки таблицы (``ocr_rows``), дальше — тот
же конвейер. Если OCR не нашёл текста — ``SkippedRow`` с причиной
``PDF_OCR_EMPTY_REASON``. Таблицы текстового слоя извлекаются
``page.extract_tables()``; если таблиц нет — text-эвристика по строкам текста
(колонки по пробелам). Нормализация цен, единицы-алиасы, слаги и ``aliases`` —
те же, что для CSV/XLSX (общий код ``_import_rows``).

Колонки: если не заданы — эвристика:

* item — первая (слева) нечисловая колонка;
* price — колонка со словом «цена»/«price» или с наибольшим числом чисел
  с двумя знаками после запятой/точки;
* unit — колонка, где чаще всего встречаются единицы кг/г/л/мл/шт/kg/l/pcs.

Если эвристика не справилась — ``DenarImportError`` с подсказкой передать
колонки явно (``item_col``/``price_col``/``unit_col``, в CLI —
``--item-col``/``--price-col``/``--unit-col``).

Числа: ``"45,90"``, ``"45.90"``, ``"45.9"``, ``"1 234,56"``, ``"45,90 руб"``
(хвост после числа — валюта/пояснение — отбрасывается; пробелы внутри числа —
разряды). Не разбирается — строка пропускается (``SkippedRow``).

Единицы-алиасы (только в импортёре, НЕ в языке): кг/кг./килограмм/kg -> kg,
г/г./гр -> kg (цена ×1000), л/л./литр/l -> l, мл -> l (цена ×1000),
шт/шт./штука/штуки/pcs -> pcs; иначе — пропуск с причиной
«неизвестная единица: <X>».

Слаг: нижний регистр, ASCII (кириллица транслитерируется), не-ASCII буквы и
пунктуация -> ``_``, ``_`` схлопываются, обрезаются по краям; если слаг
начинается с цифры — префикс ``i_``; коллизии — суффиксы ``_2``, ``_3``;
оригинал сохраняется в ``ImportedPrice.item_original``.

Словарь соответствий ``aliases`` (шаг 9, из ``alias "<оригинал>" = <item>``):
сравнение ``item_original`` точное (после strip); если наименование есть в
словаре — слаг берётся из него (``item_original`` сохраняется,
``ImportedPrice.via_alias == True``), иначе — автослаг. ``apply_aliases``
пересобирает слаги уже готового ``ImportResult`` по словарю.
"""

from __future__ import annotations

import csv
import datetime
import io
import os
import re
import sys
from collections.abc import Callable, Iterable, Mapping, Sequence
from dataclasses import dataclass, replace
from pathlib import Path

from .money import DenarTypeError, Money, MoneyFormatError
from .units import Unit

try:  # openpyxl необязателен: нужен только для .xlsx
    import openpyxl
except ImportError:  # pragma: no cover - зависит от окружения
    openpyxl = None  # type: ignore[assignment]

try:  # pdfplumber необязателен: нужен только для .pdf (шаг 10)
    import pdfplumber
except ImportError:  # pragma: no cover - зависит от окружения
    pdfplumber = None  # type: ignore[assignment]

try:  # tesserocr необязателен: нужен только для OCR сканов PDF (шаг 11)
    import tesserocr
except ImportError:  # pragma: no cover - зависит от окружения
    tesserocr = None  # type: ignore[assignment]

try:  # pypdfium2 необязателен: рендер страниц PDF в картинку для OCR (шаг 11)
    import pypdfium2 as pdfium
except ImportError:  # pragma: no cover - зависит от окружения
    pdfium = None  # type: ignore[assignment]

__all__ = [
    "HAS_OPENPYXL",
    "HAS_PDFPLUMBER",
    "HAS_PYPDFIUM2",
    "HAS_TESSEROCR",
    "OCR_COLUMN_GAP",
    "OCR_DPI",
    "OCR_MIN_CONFIDENCE",
    "PDF_MIN_TEXT_CHARS",
    "PDF_NO_TEXT_REASON",
    "PDF_OCR_EMPTY_REASON",
    "ImportedPrice",
    "ImportResult",
    "OcrWord",
    "SkippedRow",
    "UNIT_ALIASES",
    "DenarImportError",
    "apply_aliases",
    "import_pdf",
    "import_table",
    "normalize_aliases",
    "normalize_price_text",
    "ocr_available",
    "ocr_image_words",
    "ocr_rows",
    "ocr_tessdata_dir",
    "parse_price_cell",
    "read_table_rows",
    "render_pdf_page",
    "require_openpyxl",
    "require_pdfplumber",
    "require_pypdfium2",
    "require_tesserocr",
    "resolve_ocr_lang",
    "resolve_unit",
    "slugify",
]

#: True, если openpyxl установлен и чтение .xlsx доступно.
HAS_OPENPYXL: bool = openpyxl is not None

#: True, если pdfplumber установлен и чтение .pdf доступно (шаг 10).
HAS_PDFPLUMBER: bool = pdfplumber is not None

#: True, если pypdfium2 установлен и рендер страниц PDF для OCR доступен (шаг 11).
HAS_PYPDFIUM2: bool = pdfium is not None

#: True, если tesserocr установлен и OCR сканов PDF доступен (шаг 11).
HAS_TESSEROCR: bool = tesserocr is not None

#: Минимум символов текстового слоя на страницу PDF; меньше — страница-скан.
PDF_MIN_TEXT_CHARS = 50

#: Причина пропуска страницы PDF без текстового слоя (скан, OCR не запрошен).
PDF_NO_TEXT_REASON = "PDF без текстового слоя (нужен OCR)"

#: Причина пропуска страницы-скана, на которой OCR не нашёл текста (шаг 11).
PDF_OCR_EMPTY_REASON = "PDF: OCR не распознал текст на странице"

#: Разрешение рендера страницы PDF для OCR (точек на дюйм), шаг 11.
OCR_DPI = 300

#: Минимальная уверенность слова Tesseract (0..100); слабее — шум, отбрасывается.
OCR_MIN_CONFIDENCE = 30.0

#: Горизонтальный разрыв между словами (в медианных высотах слова), после
#: которого в строке OCR начинается новая колонка-ячейка.
OCR_COLUMN_GAP = 1.2

#: Переменная окружения с каталогом данных Tesseract (``*.traineddata``).
OCR_TESSDATA_ENV = "DENAR_TESSDATA"

#: Идентификатор .den: как ``IDENT`` в parser.py — ``[^\\W\\d]\\w*`` (re.UNICODE).
IDENT_RE = re.compile(r"[^\W\d]\w*")

_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")

#: Допустимые единицы-алиасы прайсов: алиас -> (Unit, множитель цены).
#: ``г``/``гр`` — цена за грамм -> за kg (×1000); ``мл`` -> за литр (×1000).
#: Формы с точкой (``кг.``, ``г.``, ``л.``, ``шт.``) перечислены явно; кроме того,
#: ``resolve_unit`` отбрасывает точку по краям, так что ``"Кг."`` == ``"кг"``.
UNIT_ALIASES: dict[str, tuple[Unit, int]] = {
    "кг": (Unit.KG, 1),
    "кг.": (Unit.KG, 1),
    "килограмм": (Unit.KG, 1),
    "kg": (Unit.KG, 1),
    "г": (Unit.KG, 1000),
    "г.": (Unit.KG, 1000),
    "гр": (Unit.KG, 1000),
    "л": (Unit.L, 1),
    "л.": (Unit.L, 1),
    "литр": (Unit.L, 1),
    "l": (Unit.L, 1),
    "мл": (Unit.L, 1000),
    "шт": (Unit.PCS, 1),
    "шт.": (Unit.PCS, 1),
    "штука": (Unit.PCS, 1),
    "штуки": (Unit.PCS, 1),
    "pcs": (Unit.PCS, 1),
}

#: Знаки-разделители разрядов внутри числа: обычный пробел, NBSP, узкий NBSP.
_SPACE_CHARS = " \u00a0\u202f"

_PRICE_PARTS_RE = re.compile(
    r"^([+-]?\d[\d" + _SPACE_CHARS + r"]*)(?:[.,](\d+))?(.*)$"
)

#: Два знака после разделителя (для эвристики колонки цены).
_TWO_DEC_RE = re.compile(r"[.,]\d{2}$")

#: Транслитерация кириллицы в латиницу (упрощённая, ГОСТ-подобная).
_TRANSLIT: dict[str, str] = {
    "а": "a",
    "б": "b",
    "в": "v",
    "г": "g",
    "д": "d",
    "е": "e",
    "ё": "e",
    "ж": "zh",
    "з": "z",
    "и": "i",
    "й": "y",
    "к": "k",
    "л": "l",
    "м": "m",
    "н": "n",
    "о": "o",
    "п": "p",
    "р": "r",
    "с": "s",
    "т": "t",
    "у": "u",
    "ф": "f",
    "х": "kh",
    "ц": "ts",
    "ч": "ch",
    "ш": "sh",
    "щ": "shch",
    "ъ": "",
    "ы": "y",
    "ь": "",
    "э": "e",
    "ю": "yu",
    "я": "ya",
    # украинские/белорусские буквы (на случай прайсов соседних стран)
    "і": "i",
    "ї": "yi",
    "є": "ye",
    "ґ": "g",
    "ў": "u",
}


class DenarImportError(ValueError):
    """Фатальная ошибка импорта прайса (файл/формат/колонки/аргументы)."""


def require_openpyxl():
    """Возвращает модуль openpyxl или понятно объясняет, чего не хватает."""
    if openpyxl is None:
        raise DenarImportError(
            "Чтение .xlsx недоступно: не установлен openpyxl. "
            "Установите его в окружение проекта: python -m pip install openpyxl. "
            "CSV-файлы импортируются без openpyxl."
        )
    return openpyxl


def require_pdfplumber():
    """Возвращает модуль pdfplumber или понятно объясняет, чего не хватает."""
    if pdfplumber is None:
        raise DenarImportError(
            "Чтение .pdf недоступно: не установлен pdfplumber. "
            "Установите его в окружение проекта: python -m pip install pdfplumber. "
            "CSV- и XLSX-файлы импортируются без pdfplumber."
        )
    return pdfplumber


def require_pypdfium2():
    """Возвращает модуль pypdfium2 или понятно объясняет, чего не хватает."""
    if pdfium is None:
        raise DenarImportError(
            "OCR сканов PDF недоступен: не установлен pypdfium2 (рендер страниц "
            "PDF в картинку). Установите его в окружение проекта: "
            "python -m pip install pypdfium2. Обычно ставится вместе с pdfplumber."
        )
    return pdfium


def require_tesserocr():
    """Возвращает модуль tesserocr или понятно объясняет, чего не хватает."""
    if tesserocr is None:
        raise DenarImportError(
            "OCR сканов PDF недоступен: не установлен tesserocr (Tesseract для "
            "Python). Установите его в окружение проекта: "
            "python -m pip install tesserocr. Также нужны данные Tesseract "
            "(rus.traineddata, eng.traineddata) — см. README, раздел "
            "«Импорт PDF-сканов (OCR)»."
        )
    return tesserocr


@dataclass(frozen=True)
class ImportedPrice:
    """Одна импортированная цена (строка прайса)."""

    item_slug: str
    item_original: str
    price: Money
    unit: Unit
    row_no: int
    raw_price: str
    raw_unit: str
    #: True, если слаг взят из словаря соответствий (``alias``), а не автослагом.
    via_alias: bool = False


@dataclass(frozen=True)
class SkippedRow:
    """Строка прайса, которая не может стать ``price``."""

    row_no: int
    reason: str
    raw_values: tuple[str, ...]


@dataclass(frozen=True)
class ImportResult:
    """Результат импорта таблицы цен."""

    prices: list[ImportedPrice]
    skipped: list[SkippedRow]
    total_rows: int

    @property
    def imported_count(self) -> int:
        """Сколько строк стало ``price``."""
        return len(self.prices)

    @property
    def skipped_count(self) -> int:
        """Сколько строк пропущено (``total_rows = imported + skipped``)."""
        return len(self.skipped)


# --- нормализация цен --------------------------------------------------------


def normalize_price_text(raw: str) -> str | None:
    """``"1 234,56 руб"`` -> ``"1234,56"``; не число -> ``None``.

    Допустимы ``"45,90"``, ``"45.90"``, ``"45.9"``, ``"1 234,56"``,
    ``"45,90 руб"``: хвост после числа (валюта, пояснение) отбрасывается,
    пробелы-разряды внутри числа удаляются. Более 2 знаков после разделителя
    или «мусор» сразу после числа (``"45,90.5"``, ``"45,907"``) — ``None``.
    """
    if not isinstance(raw, str):
        return None
    text = raw.strip()
    if not text:
        return None
    match = _PRICE_PARTS_RE.match(text)
    if match is None:
        return None
    whole, fraction, tail = match.groups()
    tail_stripped = tail.lstrip()
    if tail_stripped[:1].isdigit() or tail_stripped[:1] in (".", ","):
        return None
    whole_digits = "".join(ch for ch in whole if ch not in _SPACE_CHARS)
    if fraction is not None:
        if not 1 <= len(fraction) <= 2:
            return None
        return f"{whole_digits},{fraction}"
    return whole_digits


def parse_price_cell(raw: str) -> tuple[str, Money]:
    """``"45,90 руб"`` -> ``("45,90", Money(4590))``; не число — ``ValueError``.

    Нормализованная строка пригодна для ``price <item> <money> ...`` в .den.
    """
    normalized = normalize_price_text(raw)
    if normalized is None:
        raise ValueError(f"не число: {raw!r}")
    try:
        money = Money.parse(normalized)
    except (MoneyFormatError, DenarTypeError) as exc:  # pragma: no cover - защита
        raise ValueError(str(exc)) from None
    return normalized, money


# --- единицы-алиасы ----------------------------------------------------------


def resolve_unit(raw: str) -> tuple[Unit, int] | None:
    """``"Кг"`` -> ``(Unit.KG, 1)``, ``"г"`` -> ``(Unit.KG, 1000)``; иначе ``None``.

    Регистр и пробелы/точка по краям не важны (``"Кг."`` == ``"кг"``).
    """
    if not isinstance(raw, str):
        return None
    key = raw.strip().lower().rstrip(".").strip()
    return UNIT_ALIASES.get(key)


# --- слаги -------------------------------------------------------------------


def slugify(text: str) -> str:
    """``"Мука в/с 1 кг"`` -> ``"muka_v_s_1_kg"`` (нижний регистр, ASCII).

    Кириллица транслитерируется; не-ASCII и пунктуация/пробелы -> ``_``;
    повторы ``_`` схлопываются, края обрезаются; пустой результат -> ``item``;
    слаг не может начинаться с цифры (префикс ``i_``) — иначе он не был бы
    идентификатором .den.
    """
    if not isinstance(text, str):
        raise DenarImportError(
            f"slugify ожидает str, получено {type(text).__name__}: {text!r}"
        )
    chars: list[str] = []
    for ch in text.lower():
        if "a" <= ch <= "z" or "0" <= ch <= "9":
            chars.append(ch)
        elif ch in _TRANSLIT:
            chars.append(_TRANSLIT[ch])
        else:
            chars.append("_")
    slug = re.sub(r"_+", "_", "".join(chars)).strip("_")
    if not slug:
        return "item"
    if slug[0].isdigit():
        return f"i_{slug}"
    return slug


class _SlugRegistry:
    """Выдаёт уникальные слаги: коллизии получают суффиксы ``_2``, ``_3``..."""

    def __init__(self) -> None:
        self._used: set[str] = set()

    def _unique(self, base: str) -> str:
        candidate = base
        number = 2
        while candidate in self._used:
            candidate = f"{base}_{number}"
            number += 1
        self._used.add(candidate)
        return candidate

    def make(self, text: str) -> str:
        """Автослаг из наименования."""
        return self._unique(slugify(text))

    def claim(self, slug: str) -> str:
        """Занять заданный слаг (из ``alias``); коллизия -> ``_2``, ``_3``..."""
        return self._unique(slug)


# --- словарь соответствий (alias) ---------------------------------------------


def normalize_aliases(aliases: Mapping[str, str] | None) -> dict[str, str]:
    """Проверяет словарь ``{оригинал из прайса: slug}`` и нормализует ключи.

    ``None`` -> пустой словарь. Ключи обрезаются по краям (сравнение с
    наименованием точное, после strip); slug обязан быть идентификатором .den
    (как ``item`` в ``price``). Нарушения — ``DenarImportError``.
    """
    if aliases is None:
        return {}
    if not isinstance(aliases, Mapping):
        raise DenarImportError(
            "aliases должен быть словарём {оригинал: slug}, получено "
            f"{type(aliases).__name__}: {aliases!r}"
        )
    normalized: dict[str, str] = {}
    for original, slug in aliases.items():
        if not isinstance(original, str):
            raise DenarImportError(
                "оригинал alias должен быть строкой, получено "
                f"{type(original).__name__}: {original!r}"
            )
        if not isinstance(slug, str):
            raise DenarImportError(
                f"slug alias для {original!r} должен быть строкой, получено "
                f"{type(slug).__name__}: {slug!r}"
            )
        key = original.strip()
        if not key:
            raise DenarImportError("оригинал alias не может быть пустым")
        if not IDENT_RE.fullmatch(slug):
            raise DenarImportError(
                f"некорректный slug {slug!r} в alias для {key!r}: нужен "
                "идентификатор .den (буква или '_' в начале, далее "
                "буквы/цифры/'_'; дефис не допускается)"
            )
        previous = normalized.get(key)
        if previous is not None and previous != slug:
            raise DenarImportError(
                f"alias для {key!r} задан дважды: {previous!r} и {slug!r}"
            )
        normalized[key] = slug
    return normalized


def apply_aliases(
    result: ImportResult, aliases: Mapping[str, str] | None = None
) -> ImportResult:
    """Пересобирает слаги ``result`` с учётом словаря ``aliases``.

    Строки, чей ``item_original`` есть в словаре (точное сравнение после strip),
    получают slug из словаря (``via_alias=True``), остальные — автослаг; при
    коллизии слагов — суффиксы ``_2``, ``_3``. Пустой словарь или ``None`` —
    ``result`` возвращается как есть.
    """
    alias_map = normalize_aliases(aliases)
    if not alias_map:
        return result
    registry = _SlugRegistry()
    prices: list[ImportedPrice] = []
    for imported in result.prices:
        alias_slug = alias_map.get(imported.item_original)
        if alias_slug is not None:
            slug = registry.claim(alias_slug)
            via_alias = True
        else:
            slug = registry.make(imported.item_original)
            via_alias = False
        prices.append(replace(imported, item_slug=slug, via_alias=via_alias))
    return ImportResult(
        prices=prices, skipped=result.skipped, total_rows=result.total_rows
    )


# --- чтение таблиц -----------------------------------------------------------

#: Строка таблицы: (номер строки в файле/листе с 1, значения ячеек как строки).
RawRow = tuple[int, list[str]]


def _count_delimiter_outside_quotes(line: str, delimiter: str) -> int:
    count = 0
    in_quotes = False
    for ch in line:
        if ch == '"':
            in_quotes = not in_quotes
        elif ch == delimiter and not in_quotes:
            count += 1
    return count


def detect_csv_delimiter(text: str) -> str:
    """``";"``, ``","`` или табуляция — по первой непустой строке (вне кавычек).

    Табуляция возвращается, когда её в первой строке больше, чем ``;`` и ``,``
    (TSV и текстовые прайсы, скопированные из Excel). Если разделителей в
    первой строке нет вовсе — возвращается ``","``.
    """
    first_line = ""
    for line in text.splitlines():
        if line.strip():
            first_line = line
            break
    semicolons = _count_delimiter_outside_quotes(first_line, ";")
    commas = _count_delimiter_outside_quotes(first_line, ",")
    tabs = _count_delimiter_outside_quotes(first_line, "\t")
    if tabs > max(semicolons, commas):
        return "\t"
    return ";" if semicolons > commas else ","


def _read_csv(path: Path) -> list[RawRow]:
    if not path.exists():
        raise DenarImportError(f"файл прайса не найден: {path}")
    try:
        raw_bytes = path.read_bytes()
    except OSError as exc:
        raise DenarImportError(f"не удалось прочитать {path}: {exc}") from None
    text: str | None = None
    for encoding in ("utf-8-sig", "cp1251"):
        try:
            text = raw_bytes.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise DenarImportError(
            f"не удалось определить кодировку {path.name}: ожидается UTF-8 (с BOM "
            "или без) или cp1251"
        )
    delimiter = detect_csv_delimiter(text)
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)
    rows: list[RawRow] = []
    for row in reader:
        rows.append((reader.line_num, [str(cell) for cell in row]))
    return rows


def _cell_text(value: object) -> str:
    """Значение ячейки Excel -> строка (``None`` -> ``""``, ``520.0`` -> ``"520"``)."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, float) and value.is_integer() and abs(value) < 1e15:
        return str(int(value))
    return str(value)


def _read_xlsx(path: Path, sheet: str | None) -> list[RawRow]:
    xl = require_openpyxl()
    if not path.exists():
        raise DenarImportError(f"файл прайса не найден: {path}")
    try:
        workbook = xl.load_workbook(filename=str(path), data_only=True, read_only=True)
    except Exception as exc:  # openpyxl поднимает разные типы для битых файлов
        raise DenarImportError(f"не удалось открыть {path.name}: {exc}") from None
    try:
        if sheet is None:
            worksheet = workbook.active
        else:
            if sheet not in workbook.sheetnames:
                raise DenarImportError(
                    f"лист {sheet!r} не найден в {path.name}: есть листы "
                    f"{', '.join(repr(name) for name in workbook.sheetnames)}"
                )
            worksheet = workbook[sheet]
        rows: list[RawRow] = []
        for row_no, row in enumerate(worksheet.iter_rows(values_only=True), start=1):
            rows.append((row_no, [_cell_text(value) for value in row]))
        return rows
    finally:
        workbook.close()


def read_table_rows(path: str | Path, *, sheet: str | None = None) -> list[RawRow]:
    """Читает ``.csv``/``.txt``/``.tsv`` или ``.xlsx`` в строки ``(row_no, [ячейки])``.

    Текстовые файлы (``.csv``, ``.txt``, ``.tsv``) читаются одинаково — как CSV
    с разделителем ``;``, ``,`` или табуляцией (по первой строке). ``row_no`` —
    номер строки в файле (CSV: номер записи по ``line_num``; XLSX: номер строки
    листа), с 1. Формат — по расширению; иначе ``DenarImportError``.
    """
    file_path = Path(path)
    suffix = file_path.suffix.lower()
    if suffix in (".csv", ".txt", ".tsv"):
        return _read_csv(file_path)
    if suffix in (".xlsx", ".xlsm"):
        return _read_xlsx(file_path, sheet)
    raise DenarImportError(
        f"неподдерживаемый формат {suffix or '(без расширения)'}: ожидается .csv, "
        ".txt, .tsv или .xlsx (старый формат .xls сохраните как .xlsx; PDF "
        "импортируется через import_pdf / CLI по расширению .pdf)"
    )


# --- эвристика колонок -------------------------------------------------------

_COLUMNS_HINT = (
    "укажите колонки явно: item_col/price_col/unit_col "
    "(в CLI — --item-col/--price-col/--unit-col), нумерация с 1"
)


def _guess_item_col(data: list[RawRow], ncols: int) -> int | None:
    """Первая слева колонка, где есть хотя бы одно нечисловое значение."""
    for idx in range(ncols):
        cells = [
            row[idx].strip()
            for _, row in data
            if idx < len(row) and row[idx].strip()
        ]
        if not cells:
            continue
        if any(normalize_price_text(cell) is None for cell in cells):
            return idx
    return None


def _guess_price_col(data: list[RawRow], ncols: int, exclude: set[int]) -> int | None:
    """Колонка цены: приоритет — «цена»/«price», затем числа с 2 знаками."""
    best: tuple[tuple[int, int, int], int] | None = None
    for idx in range(ncols):
        if idx in exclude:
            continue
        cells = [
            row[idx].strip()
            for _, row in data
            if idx < len(row) and row[idx].strip()
        ]
        if not cells:
            continue
        keyword = any(
            "цена" in cell.lower() or "price" in cell.lower() for cell in cells
        )
        numeric = 0
        two_decimals = 0
        for cell in cells:
            normalized = normalize_price_text(cell)
            if normalized is not None:
                numeric += 1
                if _TWO_DEC_RE.search(normalized):
                    two_decimals += 1
        if numeric == 0:
            continue
        key = (int(keyword), two_decimals, numeric)
        if best is None or key > best[0]:
            best = (key, idx)
    return None if best is None else best[1]


def _guess_unit_col(data: list[RawRow], ncols: int, exclude: set[int]) -> int | None:
    """Колонка единиц: где больше всего значений из ``UNIT_ALIASES``."""
    best: tuple[int, int] | None = None
    for idx in range(ncols):
        if idx in exclude:
            continue
        matches = sum(
            1
            for _, row in data
            if idx < len(row) and resolve_unit(row[idx]) is not None
        )
        if matches and (best is None or matches > best[0]):
            best = (matches, idx)
    return None if best is None else best[1]


def _explicit_col(value: object, name: str, ncols: int) -> int | None:
    """Проверяет явный номер колонки (с 1) и возвращает индекс с 0."""
    if value is None:
        return None
    if isinstance(value, bool) or not isinstance(value, int):
        raise DenarImportError(
            f"{name} должен быть целым номером колонки (нумерация с 1), "
            f"получено {type(value).__name__}: {value!r}"
        )
    if value < 1 or value > ncols:
        raise DenarImportError(
            f"{name}={value} вне таблицы: всего колонок {ncols} (нумерация с 1)"
        )
    return value - 1


def _resolve_columns(
    data: list[RawRow],
    ncols: int,
    item_col: int | None,
    price_col: int | None,
    unit_col: int | None,
) -> tuple[int, int, int]:
    item_idx = _explicit_col(item_col, "item_col", ncols)
    if item_idx is None:
        item_idx = _guess_item_col(data, ncols)
        if item_idx is None:
            raise DenarImportError(
                "не удалось определить колонку наименования (item): нет ни одной "
                f"текстовой колонки; {_COLUMNS_HINT}"
            )
    price_idx = _explicit_col(price_col, "price_col", ncols)
    if price_idx is None:
        price_idx = _guess_price_col(data, ncols, {item_idx})
        if price_idx is None:
            raise DenarImportError(
                "не удалось определить колонку цены (price): нет числовой колонки; "
                f"{_COLUMNS_HINT}"
            )
    unit_idx = _explicit_col(unit_col, "unit_col", ncols)
    if unit_idx is None:
        unit_idx = _guess_unit_col(data, ncols, {item_idx, price_idx})
        if unit_idx is None:
            raise DenarImportError(
                "не удалось определить колонку единицы измерения (unit): не найдено "
                "значений кг/г/л/мл/шт/kg/l/pcs; " + _COLUMNS_HINT
            )
    return item_idx, price_idx, unit_idx


# --- импорт ------------------------------------------------------------------


def _validate_source_args(
    source_id: str, source_name: str | None, date: str | None
) -> None:
    if not isinstance(source_id, str) or not IDENT_RE.fullmatch(source_id.strip()):
        raise DenarImportError(
            f"некорректный идентификатор source {source_id!r}: нужен идентификатор "
            ".den (буква или '_' в начале, далее буквы/цифры/'_'; дефис не "
            "допускается); латиница в нижнем регистре — рекомендуемый стиль"
        )
    if source_name is not None:
        if not isinstance(source_name, str):
            raise DenarImportError(
                f"source_name должен быть строкой, получено "
                f"{type(source_name).__name__}"
            )
        if '"' in source_name or "\n" in source_name or "\r" in source_name:
            raise DenarImportError(
                "название source не должно содержать двойных кавычек и переводов "
                "строк"
            )
    if date is not None:
        if not isinstance(date, str) or not _DATE_RE.match(date):
            raise DenarImportError(
                f"некорректная дата {date!r}: ожидается YYYY-MM-DD"
            )
        try:
            datetime.date.fromisoformat(date)
        except ValueError:
            raise DenarImportError(
                f"некорректная дата {date!r}: такого дня нет в календаре"
            ) from None


def import_table(
    path: str | Path,
    *,
    source_id: str,
    source_name: str | None = None,
    date: str | None = None,
    sheet: str | None = None,
    item_col: int | None = None,
    price_col: int | None = None,
    unit_col: int | None = None,
    skip_rows: int = 0,
    aliases: Mapping[str, str] | None = None,
) -> ImportResult:
    """Импортирует прайс (CSV/TXT/TSV/XLSX) в ``ImportResult``.

    ``skip_rows`` — сколько первых строк таблицы пропустить (заголовок и т.п.);
    ``row_no`` у цен и пропусков — номер строки в исходной таблице (с 1).
    Полностью пустые строки игнорируются и в ``total_rows`` не входят:
    ``total_rows == imported_count + skipped_count``.

    ``aliases`` — словарь соответствий ``{оригинал из прайса: slug}`` (строки
    ``alias "<оригинал>" = <item>`` из .den): при точном совпадении (после
    strip) ``item_slug`` берётся из словаря, ``item_original`` сохраняется,
    ``ImportedPrice.via_alias == True``; остальные строки — автослаг.
    """
    _validate_source_args(source_id, source_name, date)
    _validate_skip_rows(skip_rows)
    alias_map = normalize_aliases(aliases)
    rows = read_table_rows(path, sheet=sheet)
    return _import_rows(
        _prepare_rows(rows, Path(path).name, skip_rows),
        item_col=item_col,
        price_col=price_col,
        unit_col=unit_col,
        alias_map=alias_map,
    )


def _validate_skip_rows(skip_rows: int) -> None:
    """Проверяет ``skip_rows`` (целое >= 0), иначе ``DenarImportError``."""
    if isinstance(skip_rows, bool) or not isinstance(skip_rows, int) or skip_rows < 0:
        raise DenarImportError(
            f"skip_rows должен быть целым >= 0, получено {skip_rows!r}"
        )


def _prepare_rows(rows: list[RawRow], file_name: str, skip_rows: int) -> list[RawRow]:
    """Убирает пустые строки, применяет ``skip_rows``; нет данных — ошибка."""
    data = [
        (row_no, row) for row_no, row in rows if any(cell.strip() for cell in row)
    ]
    data = data[skip_rows:]
    if not data:
        raise DenarImportError(
            f"в таблице {file_name} нет строк с данными"
            + (f" (после пропуска первых {skip_rows})" if skip_rows else "")
        )
    return data


def _import_rows(
    data: list[RawRow],
    *,
    item_col: int | None,
    price_col: int | None,
    unit_col: int | None,
    alias_map: dict[str, str],
) -> ImportResult:
    """Общая часть ``import_table``/``import_pdf``: колонки, цены, единицы, слаги.

    ``data`` — непустые строки после ``skip_rows`` (см. ``_prepare_rows``);
    ``row_no`` цен и пропусков — номера строк из ``data``.
    """
    ncols = max(len(row) for _, row in data)
    item_idx, price_idx, unit_idx = _resolve_columns(
        data, ncols, item_col, price_col, unit_col
    )

    registry = _SlugRegistry()
    prices: list[ImportedPrice] = []
    skipped: list[SkippedRow] = []

    for row_no, row in data:
        raw_values = tuple(row)

        def cell(index: int) -> str:
            return row[index].strip() if index < len(row) else ""

        item_original = cell(item_idx)
        if not item_original:
            skipped.append(SkippedRow(row_no, "пустое наименование", raw_values))
            continue
        raw_price = cell(price_idx)
        if not raw_price:
            skipped.append(SkippedRow(row_no, "пустая цена", raw_values))
            continue
        try:
            _normalized, money = parse_price_cell(raw_price)
        except ValueError:
            skipped.append(
                SkippedRow(row_no, f"некорректная цена: {raw_price!r}", raw_values)
            )
            continue
        raw_unit = cell(unit_idx)
        if not raw_unit:
            skipped.append(SkippedRow(row_no, "единица не указана", raw_values))
            continue
        unit_alias = resolve_unit(raw_unit)
        if unit_alias is None:
            skipped.append(
                SkippedRow(row_no, f"неизвестная единица: {raw_unit}", raw_values)
            )
            continue
        unit, multiplier = unit_alias
        if multiplier != 1:
            money = money * multiplier
        alias_slug = alias_map.get(item_original)
        if alias_slug is not None:
            slug = registry.claim(alias_slug)
            via_alias = True
        else:
            slug = registry.make(item_original)
            via_alias = False
        prices.append(
            ImportedPrice(
                item_slug=slug,
                item_original=item_original,
                price=money,
                unit=unit,
                row_no=row_no,
                raw_price=raw_price,
                raw_unit=raw_unit,
                via_alias=via_alias,
            )
        )

    return ImportResult(prices=prices, skipped=skipped, total_rows=len(data))


# --- OCR сканов PDF (шаг 11) -------------------------------------------------


@dataclass(frozen=True)
class OcrWord:
    """Слово, распознанное OCR: текст, рамка (пиксели рендера) и уверенность."""

    text: str
    left: int
    top: int
    right: int
    bottom: int
    confidence: float = 100.0


def ocr_tessdata_dir() -> Path | None:
    """Каталог данных Tesseract (``*.traineddata``) или ``None``, если его нет.

    Порядок поиска: переменная окружения ``DENAR_TESSDATA``, затем
    ``TESSDATA_PREFIX``, ``<окружение>/share/tessdata`` (``sys.prefix``) и
    ``tessdata`` рядом с пакетом ``tesserocr``. Берётся первый существующий
    каталог, в котором есть хотя бы один файл ``*.traineddata``.
    """
    candidates: list[Path] = []
    for name in (OCR_TESSDATA_ENV, "TESSDATA_PREFIX"):
        value = os.environ.get(name)
        if value:
            candidates.append(Path(value))
    candidates.append(Path(sys.prefix) / "share" / "tessdata")
    if tesserocr is not None:
        candidates.append(Path(tesserocr.__file__).parent / "tessdata")
    for candidate in candidates:
        if candidate.is_dir() and any(candidate.glob("*.traineddata")):
            return candidate
    return None


def resolve_ocr_lang(lang: str | None, tessdata_dir: str | Path) -> str:
    """Языки Tesseract (``rus+eng``) с проверкой установленных ``*.traineddata``.

    ``lang=None`` — все установленные из ``rus``/``eng`` (порядок rus, eng);
    если ни одного нет — ``DenarImportError``. Явный ``lang`` (например,
    ``rus+eng``) обязан состоять только из установленных языков.
    """
    directory = Path(tessdata_dir)
    installed = sorted(path.stem for path in directory.glob("*.traineddata"))
    if lang is None:
        picked = [name for name in ("rus", "eng") if name in installed]
        if not picked:
            raise DenarImportError(
                f"в каталоге данных Tesseract {directory} нет rus.traineddata и "
                "eng.traineddata"
                + (f" (есть: {', '.join(installed)})" if installed else "")
            )
        return "+".join(picked)
    parts = [part.strip() for part in str(lang).split("+") if part.strip()]
    if not parts:
        raise DenarImportError(f"пустой язык OCR: {lang!r}")
    missing = [part for part in parts if part not in installed]
    if missing:
        raise DenarImportError(
            f"нет данных Tesseract для языка {missing[0]!r}: ожидается "
            f"{missing[0]}.traineddata в {directory}"
        )
    return "+".join(parts)


def ocr_available() -> bool:
    """True, если OCR сканов PDF доступен: tesserocr, pypdfium2 и данные Tesseract."""
    return (
        tesserocr is not None
        and pdfium is not None
        and ocr_tessdata_dir() is not None
    )


def _tessdata_hint() -> str:
    """Подсказка, куда положить данные Tesseract, если они не найдены."""
    return (
        "OCR недоступен: не найдены данные Tesseract (rus.traineddata / "
        "eng.traineddata). Скачайте их в "
        f"{Path(sys.prefix) / 'share' / 'tessdata'} или укажите свой каталог в "
        f"переменной окружения {OCR_TESSDATA_ENV} (см. README, раздел "
        "«Импорт PDF-сканов (OCR)»)."
    )


def render_pdf_page(path: str | Path, page_no: int, *, dpi: int = OCR_DPI):
    """Рендерит страницу PDF (нумерация с 1) в PIL-картинку в градациях серого.

    Нужен ``pypdfium2`` (иначе ``DenarImportError``); ``dpi`` — разрешение
    рендера (для OCR по умолчанию ``OCR_DPI`` = 300).
    """
    module = require_pypdfium2()
    file_path = Path(path)
    try:
        document = module.PdfDocument(str(file_path))
    except Exception as exc:  # pypdfium2 поднимает разные типы для битых файлов
        raise DenarImportError(
            f"не удалось открыть {file_path.name} для рендера: {exc}"
        ) from None
    try:
        total = len(document)
        if not 1 <= page_no <= total:
            raise DenarImportError(
                f"страница {page_no} вне {file_path.name}: всего страниц {total}"
            )
        try:
            image = document[page_no - 1].render(scale=dpi / 72).to_pil()
        except Exception as exc:  # pragma: no cover - защита от pypdfium2/Pillow
            raise DenarImportError(
                f"не удалось отрендерить страницу {page_no} из {file_path.name}: "
                f"{exc}"
            ) from None
        return image.convert("L")
    finally:
        document.close()


def ocr_image_words(
    image: object, *, lang: str | None = None, tessdata: str | Path | None = None
) -> list[OcrWord]:
    """Распознаёт слова на картинке (PIL) через Tesseract -> ``list[OcrWord]``.

    ``lang`` — языки Tesseract (``rus``/``eng``/``rus+eng``; ``None`` —
    установленные из rus/eng), ``tessdata`` — каталог данных Tesseract
    (``None`` — ``ocr_tessdata_dir()``). Нет tesserocr/данных —
    ``DenarImportError`` с подсказкой.
    """
    module = require_tesserocr()
    if tessdata is None:
        directory = ocr_tessdata_dir()
        if directory is None:
            raise DenarImportError(_tessdata_hint())
    else:
        directory = Path(tessdata)
        if not directory.is_dir():
            raise DenarImportError(f"каталог данных Tesseract не найден: {directory}")
    language = resolve_ocr_lang(lang, directory)
    level = module.RIL.WORD
    words: list[OcrWord] = []
    try:
        with module.PyTessBaseAPI(
            path=str(directory), lang=language, psm=module.PSM.AUTO
        ) as api:
            api.SetImage(image)
            api.Recognize()
            iterator = api.GetIterator()
            for result in module.iterate_level(iterator, level):
                text = " ".join(result.GetUTF8Text(level).split())
                if not text:
                    continue
                left, top, right, bottom = result.BoundingBox(level)
                words.append(
                    OcrWord(
                        text=text,
                        left=left,
                        top=top,
                        right=right,
                        bottom=bottom,
                        confidence=float(result.Confidence(level)),
                    )
                )
    except DenarImportError:
        raise
    except Exception as exc:  # tesserocr поднимает RuntimeError и т.п.
        raise DenarImportError(f"OCR не удался (язык {language}): {exc}") from None
    return words


def ocr_rows(words: Iterable[OcrWord]) -> list[list[str]]:
    """Слова OCR с координатами -> строки таблицы (список ячеек строки).

    Отбрасывается шум: пустые слова, слова без букв/цифр (``|`` — линии сетки
    на скане) и слова с ``confidence`` ниже ``OCR_MIN_CONFIDENCE``. Строки
    собираются по вертикали: слово попадает в текущую строку, если центр его
    рамки отстоит от центра строки не больше, чем на половину меньшей высоты
    (слова или строки). Внутри строки слова идут слева направо: разрыв больше
    ``OCR_COLUMN_GAP`` медианных высот слова начинает новую ячейку (колонку),
    меньший разрыв склеивает слова через пробел (``Мука`` + ``в/с`` ->
    ``Мука в/с``). Строки — сверху вниз.
    """
    kept = [
        word
        for word in words
        if word.confidence >= OCR_MIN_CONFIDENCE
        and word.bottom > word.top
        and any(ch.isalnum() for ch in word.text)
    ]
    if not kept:
        return []
    heights = sorted(word.bottom - word.top for word in kept)
    gap_limit = OCR_COLUMN_GAP * heights[len(heights) // 2]

    lines: list[list[OcrWord]] = []
    line_center = 0.0
    line_height = 0.0
    for word in sorted(kept, key=lambda w: ((w.top + w.bottom) / 2, w.left)):
        center = (word.top + word.bottom) / 2
        height = word.bottom - word.top
        if lines and abs(center - line_center) <= 0.5 * min(height, line_height):
            current = lines[-1]
            current.append(word)
            line_center = sum((w.top + w.bottom) / 2 for w in current) / len(current)
            line_height = sum(w.bottom - w.top for w in current) / len(current)
        else:
            lines.append([word])
            line_center = center
            line_height = height

    rows: list[list[str]] = []
    for line in lines:
        cells: list[list[str]] = []
        right_edge: int | None = None
        for word in sorted(line, key=lambda w: w.left):
            text = " ".join(word.text.split())
            if right_edge is None or word.left - right_edge > gap_limit:
                cells.append([text])
            else:
                cells[-1].append(text)
            right_edge = word.right if right_edge is None else max(right_edge, word.right)
        rows.append([" ".join(cell) for cell in cells])
    return rows


def _ocr_page_rows(
    path: Path,
    page_no: int,
    *,
    ocr_lang: str | None,
    ocr_dpi: int,
    ocr_engine: Callable[[object], Sequence[OcrWord]] | None,
) -> list[list[str]]:
    """Строки-ячейки страницы-скана: рендер -> слова OCR -> ``ocr_rows``."""
    image = render_pdf_page(path, page_no, dpi=ocr_dpi)
    if ocr_engine is None:
        words = ocr_image_words(image, lang=ocr_lang)
    else:
        try:
            words = list(ocr_engine(image))
        except DenarImportError:
            raise
        except Exception as exc:  # пользовательский движок/заглушка
            raise DenarImportError(
                f"OCR-движок не смог обработать страницу {page_no} из "
                f"{path.name}: {exc}"
            ) from None
    return ocr_rows(words)


def _validate_ocr_dpi(ocr_dpi: int) -> None:
    """Проверяет ``ocr_dpi`` (целое 72..600), иначе ``DenarImportError``."""
    if (
        isinstance(ocr_dpi, bool)
        or not isinstance(ocr_dpi, int)
        or not 72 <= ocr_dpi <= 600
    ):
        raise DenarImportError(
            f"ocr_dpi должен быть целым в диапазоне 72..600, получено {ocr_dpi!r}"
        )


def _require_ocr(ocr_engine: Callable[[object], Sequence[OcrWord]] | None) -> None:
    """Проверяет доступность OCR до чтения PDF (быстрый отказ с подсказкой)."""
    require_pypdfium2()
    if ocr_engine is not None:
        return
    require_tesserocr()
    if ocr_tessdata_dir() is None:
        raise DenarImportError(_tessdata_hint())


# --- чтение PDF с текстовым слоем (шаг 10) -----------------------------------

#: В text-эвристике PDF колонки разделяются двумя и более пробелами.
_MULTI_SPACE_RE = re.compile(r"\s{2,}")


def _pdf_cell_text(value: object) -> str:
    """Значение ячейки PDF -> строка в одну линию (``None`` -> ``""``)."""
    if value is None:
        return ""
    return " ".join(str(value).split())


def _pdf_text_rows(text: str) -> list[list[str]]:
    """Text-эвристика для PDF без таблиц: строки текста -> колонки.

    Строка режется по двум и более пробелам; если таких нет (pdfplumber
    схлопнул пробелы в один) и строка кончается на ``<цена> <единица>`` —
    наименование берётся целиком слева от них (``Мука в/с 60,00 кг`` ->
    ``["Мука в/с", "60,00", "кг"]``); иначе — разбиение по пробелам.
    """
    rows: list[list[str]] = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        cells = [cell.strip() for cell in _MULTI_SPACE_RE.split(line)]
        if len(cells) < 2:
            tokens = line.split()
            if (
                len(tokens) >= 3
                and normalize_price_text(tokens[-2]) is not None
                and resolve_unit(tokens[-1]) is not None
            ):
                cells = [" ".join(tokens[:-2]), tokens[-2], tokens[-1]]
            else:
                cells = tokens
        rows.append(cells)
    return rows


def _pdf_page_rows(page, text: str) -> list[list[str]]:
    """Строки таблиц страницы PDF (``extract_tables``); таблиц нет — text-эвристика."""
    table_rows: list[list[str]] = []
    try:
        tables = page.extract_tables() or []
    except Exception:  # pragma: no cover - защита от нестандартных таблиц
        tables = []
    for table in tables:
        for row in table:
            table_rows.append([_pdf_cell_text(cell) for cell in row])
    if any(any(cell for cell in row) for row in table_rows):
        return table_rows
    return _pdf_text_rows(text)


def _read_pdf(
    path: Path,
    *,
    ocr: bool = False,
    ocr_lang: str | None = None,
    ocr_dpi: int = OCR_DPI,
    ocr_engine: Callable[[object], Sequence[OcrWord]] | None = None,
) -> tuple[list[RawRow], list[SkippedRow]]:
    """Читает PDF: ``(строки, пропущенные страницы-сканы)``.

    Страницы с текстовым слоем короче ``PDF_MIN_TEXT_CHARS`` символов (после
    strip) считаются сканами. Без OCR каждая даёт ``SkippedRow`` с ``row_no``
    = номер страницы (с 1) и причиной ``PDF_NO_TEXT_REASON``; с ``ocr=True``
    страница рендерится (``render_pdf_page``) и распознаётся (``ocr_engine``
    или ``ocr_image_words``): строки ``ocr_rows`` попадают в общий список, а
    если текста нет — ``SkippedRow`` с причиной ``PDF_OCR_EMPTY_REASON``.
    ``row_no`` строк — сквозной номер извлечённой строки по документу (с 1).
    """
    pdf = require_pdfplumber()
    if not path.exists():
        raise DenarImportError(f"файл прайса не найден: {path}")
    try:
        document = pdf.open(str(path))
    except Exception as exc:  # pdfplumber/pdfminer поднимают разные типы
        raise DenarImportError(f"не удалось открыть {path.name}: {exc}") from None
    rows: list[RawRow] = []
    skipped_pages: list[SkippedRow] = []
    try:
        try:
            pages = list(document.pages)
        except Exception as exc:  # pragma: no cover - битый/зашифрованный PDF
            raise DenarImportError(
                f"не удалось открыть {path.name}: {exc}"
            ) from None
        for page_no, page in enumerate(pages, start=1):
            try:
                text = page.extract_text() or ""
            except Exception as exc:  # pragma: no cover - защита от pdfminer
                raise DenarImportError(
                    f"не удалось прочитать текст страницы {page_no} из "
                    f"{path.name}: {exc}"
                ) from None
            if len(text.strip()) < PDF_MIN_TEXT_CHARS:
                if not ocr:
                    skipped_pages.append(SkippedRow(page_no, PDF_NO_TEXT_REASON, ()))
                    continue
                ocr_cells = _ocr_page_rows(
                    path,
                    page_no,
                    ocr_lang=ocr_lang,
                    ocr_dpi=ocr_dpi,
                    ocr_engine=ocr_engine,
                )
                if not ocr_cells:
                    skipped_pages.append(
                        SkippedRow(page_no, PDF_OCR_EMPTY_REASON, ())
                    )
                    continue
                for cells in ocr_cells:
                    rows.append((len(rows) + 1, cells))
                continue
            for cells in _pdf_page_rows(page, text):
                rows.append((len(rows) + 1, cells))
    finally:
        document.close()
    return rows, skipped_pages


def import_pdf(
    path: str | Path,
    *,
    source_id: str,
    source_name: str | None = None,
    date: str | None = None,
    item_col: int | None = None,
    price_col: int | None = None,
    unit_col: int | None = None,
    skip_rows: int = 0,
    aliases: Mapping[str, str] | None = None,
    ocr: bool = False,
    ocr_lang: str | None = None,
    ocr_dpi: int = OCR_DPI,
    ocr_engine: Callable[[object], Sequence[OcrWord]] | None = None,
) -> ImportResult:
    """Импортирует прайс из PDF (текстовый слой и OCR сканов) в ``ImportResult``.

    Страницы, где ``page.extract_text()`` вернул меньше ``PDF_MIN_TEXT_CHARS``
    (50) символов, считаются сканами: без OCR в строки они не попадают, каждая
    даёт ``SkippedRow(row_no=<номер страницы>, reason=PDF_NO_TEXT_REASON)``.
    Таблицы извлекаются ``page.extract_tables()``; если на странице таблиц нет
    — text-эвристика по строкам текста (колонки по пробелам). Дальше всё как
    у ``import_table``: эвристика/явные ``item_col``/``price_col``/``unit_col``,
    ``skip_rows``, нормализация цен, единицы-алиасы, слаги, ``aliases``.

    OCR (шаг 11): ``ocr=True`` включает распознавание страниц-сканов: страница
    рендерится в картинку (``ocr_dpi``, по умолчанию 300 DPI) и распознаётся
    Tesseract (``tesserocr``; языки — ``ocr_lang``, по умолчанию rus+eng из
    установленных, данные — ``ocr_tessdata_dir()``), слова с координатами
    собираются в строки таблицы (``ocr_rows``). ``ocr_engine`` — свой движок
    ``(PIL-картинка) -> Sequence[OcrWord]`` (для тестов: тогда tesserocr и
    данные Tesseract не нужны, но ``pypdfium2`` нужен). Если текст на
    странице-скане не распознан — ``SkippedRow(row_no=<номер страницы>,
    reason=PDF_OCR_EMPTY_REASON)``. Нет tesserocr/``pypdfium2``/данных
    Tesseract при ``ocr=True`` — ``DenarImportError`` с подсказкой.

    Если текстового слоя нет ни на одной странице (и OCR не запрошен),
    возвращается результат без цен: ``prices=[]``, ``skipped`` — по строке на
    страницу с причиной ``PDF_NO_TEXT_REASON``, ``total_rows == len(skipped)``
    (CLI печатает «нужен OCR», код 2, черновик не создаётся). ``row_no``
    строк — сквозной номер извлечённой строки (с 1), включая строки OCR;
    ``total_rows == imported_count + skipped_count``.
    """
    _validate_source_args(source_id, source_name, date)
    _validate_skip_rows(skip_rows)
    if ocr:
        _validate_ocr_dpi(ocr_dpi)
        _require_ocr(ocr_engine)
    alias_map = normalize_aliases(aliases)
    file_path = Path(path)
    if file_path.suffix.lower() != ".pdf":
        raise DenarImportError(
            "import_pdf ожидает .pdf, получено "
            f"{file_path.suffix or '(без расширения)'}: {file_path.name}"
        )
    rows, skipped_pages = _read_pdf(
        file_path,
        ocr=ocr,
        ocr_lang=ocr_lang,
        ocr_dpi=ocr_dpi,
        ocr_engine=ocr_engine,
    )
    if not rows:
        if skipped_pages:
            return ImportResult(
                prices=[], skipped=skipped_pages, total_rows=len(skipped_pages)
            )
        raise DenarImportError(f"в таблице {file_path.name} нет строк с данными")
    result = _import_rows(
        _prepare_rows(rows, file_path.name, skip_rows),
        item_col=item_col,
        price_col=price_col,
        unit_col=unit_col,
        alias_map=alias_map,
    )
    if not skipped_pages:
        return result
    return ImportResult(
        prices=result.prices,
        skipped=[*result.skipped, *skipped_pages],
        total_rows=result.total_rows + len(skipped_pages),
    )




