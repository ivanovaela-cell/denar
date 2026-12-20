"""CLI импорта прайсов Excel/CSV/PDF в черновик .den (шаги 8-11).

Запуск: ``denar import ...`` (единая команда; без аргументов — мастер импорта)
или ``python -m denar.import_prices ...`` — аргументы и коды возврата одни и те же:

    python -m denar.import_prices прайс.xlsx --source market3 --out examples/market3.den
        [--name "Прайс из прайс.xlsx"] [--date "YYYY-MM-DD"] [--sheet "Лист1"]
        [--item-col 1 --price-col 2 --unit-col 3] [--skip-rows 1]
        [--merge | --add-only | --dry-run]
    python -m denar.import_prices прайс.pdf --source market4 --out examples/market4.den --skip-rows 1
    python -m denar.import_prices скан.pdf --source market5 --out examples/market5.den --skip-rows 1 --ocr
        [--ocr-lang rus+eng]

Коды возврата:

* 0 — всё импортировано;
* 2 — есть пропущенные строки (файл .den всё равно создаётся/обновляется),
  либо PDF без текстового слоя (скан), а ``--ocr`` не задан: тогда в stdout
  «PDF без текстового слоя, нужен OCR (повторите с --ocr)», файл не создаётся
  и не меняется; либо ``--ocr`` не распознал текст ни на одной странице:
  stdout «PDF: OCR не распознал текст ни на одной странице», файл не пишется;
* 1 — фатальная ошибка (файл не тронут; сообщение в stderr).

Режимы (взаимоисключающие; два флага сразу — ошибка CLI, код 1):

* по умолчанию: если ``--out`` существует — merge, иначе создание черновика;
* ``--merge``: обновить ``price`` импортированных item для этого source,
  добавить новые ``price``, не трогая norm/yield/rule/round/check/комментарии
  и не удаляя ``price``, которых нет в таблице;
* ``--add-only``: добавить только новые item, существующие ``price`` не трогать;
* ``--dry-run``: показать план (added/updated/unchanged/skipped), файл не писать.

Коллизия source id: если ``source <id>`` уже объявлен в ``--out`` — остаётся
существующее объявление (название и дата не меняются), в stdout печатается
предупреждение «Внимание: source ... уже объявлен»; новые ``price`` ссылаются
на этот source.

Alias (шаг 9): при обновлении существующего ``--out`` читаются строки
``alias "<оригинал из прайса>" = <item>`` и применяются к строкам прайса
(``importers.apply_aliases``): «Мука в/с» обновляет ``price flour``, а не
создаёт новый item. Строки ``alias`` в ``--out`` не дублируются и не
изменяются. Новые ``price``, строки которых не попали в alias, сопровождаются
предупреждением «новый item: <slug> (оригинал: "..."), проверьте, не дубль ли».

PDF (шаг 10): файл ``.pdf`` читается через ``importers.import_pdf`` (текстовый
слой): таблицы pdfplumber, иначе text-эвристика; колонки, цены, единицы, слаги,
alias из ``--out`` и режимы merge/add-only/dry-run — те же, что для CSV/XLSX.
Страницы без текстового слоя (меньше 50 символов) дают ``SkippedRow`` с
причиной «PDF без текстового слоя (нужен OCR)»; если текста нет ни на одной
странице — см. код 2 выше (черновик не создаётся).

OCR (шаг 11): ``--ocr`` распознаёт страницы-сканы: рендер 300 DPI (pypdfium2)
+ Tesseract (tesserocr; данные — ``rus.traineddata``/``eng.traineddata`` в
каталоге ``DENAR_TESSDATA`` / ``<venv>/share/tessdata``), слова с координатами
собираются в строки таблицы; дальше — тот же конвейер (колонки, цены, единицы,
слаги, alias, режимы). ``--ocr-lang`` — языки Tesseract (по умолчанию rus+eng
из установленных). ``--ocr`` применим только к ``.pdf``; ``--ocr-lang`` без
``--ocr`` — ошибка CLI (код 1). Нет tesserocr/pypdfium2/данных Tesseract —
код 1 с подсказкой в stderr, файл не тронут.
"""

from __future__ import annotations

import argparse
import datetime
import json
import sys
from dataclasses import dataclass
from pathlib import Path

from ._console import setup_console
from .importers import (
    PDF_NO_TEXT_REASON,
    PDF_OCR_EMPTY_REASON,
    DenarImportError,
    ImportedPrice,
    ImportResult,
    apply_aliases,
    import_pdf,
    import_table,
)
from .money import Money
from .parser import DenarSyntaxError, Token, parse, tokenize_line
from .units import Unit

__all__ = [
    "Change",
    "DenUpdate",
    "build_arg_parser",
    "format_import_summary",
    "format_new_draft",
    "main",
    "new_draft_update",
    "plan_merge",
]


@dataclass(frozen=True)
class Change:
    """Изменение ``price`` при импорте: ``kind`` — added / updated / unchanged."""

    kind: str
    imported: ImportedPrice
    line_no: int | None = None
    old_money: Money | None = None
    old_unit: Unit | None = None


@dataclass(frozen=True)
class DenUpdate:
    """Итог планирования импорта: новый текст .den, изменения и предупреждения."""

    text: str
    added: list[Change]
    updated: list[Change]
    unchanged: list[Change]
    warnings: list[str]


def _comment_text(text: str) -> str:
    """Текст оригинала для строки-комментария (без переводов строк)."""
    cleaned = " ".join(text.split())
    return cleaned or "-"


def _format_price_lines(
    prices: list[ImportedPrice],
    *,
    source_id: str,
    item_width: int,
    unit_width: int,
    eol: str = "\n",
) -> list[str]:
    """Строки ``price <slug> <money> per <unit> from <source>   # "оригинал", строка N``."""
    lines: list[str] = []
    for imported in prices:
        lines.append(
            f"price {imported.item_slug:<{item_width}} {imported.price} per "
            f"{imported.unit.value:<{unit_width}} from {source_id}   "
            f'# "{_comment_text(imported.item_original)}", '
            f"строка {imported.row_no}{eol}"
        )
    return lines


def _widths(prices: list[ImportedPrice], extra_items=(), extra_units=()) -> tuple[int, int]:
    """Ширины колонок item/unit для выравнивания блока ``price``."""
    item_width = max(
        [len(imported.item_slug) for imported in prices] + [len(item) for item in extra_items],
        default=0,
    )
    unit_width = max(
        [len(imported.unit.value) for imported in prices] + [len(unit) for unit in extra_units],
        default=0,
    )
    return item_width, max(unit_width, 1)


def format_new_draft(
    result: ImportResult,
    *,
    source_id: str,
    source_name: str,
    date: str,
    source_file: str,
) -> str:
    """Полный текст нового черновика .den для ``result``.

    Шапка: ``# Черновик импорта из <файл> (<дата>)`` и таблица соответствий
    ``#   <slug> <-> <оригинал>``, затем ``source`` и строки ``price``
    с комментарием ``# "<оригинал>", строка N``.
    """
    lines = [
        f"# Черновик импорта из {source_file} ({date})",
        "# Соответствие: slug <-> оригинал",
    ]
    for imported in result.prices:
        lines.append(
            f"#   {imported.item_slug} <-> {_comment_text(imported.item_original)}"
        )
    lines.append(f'source {source_id} "{source_name}" date "{date}"')
    item_width, unit_width = _widths(result.prices)
    lines.extend(
        line.rstrip("\n")
        for line in _format_price_lines(
            result.prices,
            source_id=source_id,
            item_width=item_width,
            unit_width=unit_width,
        )
    )
    return "\n".join(lines) + "\n"


def new_draft_update(
    result: ImportResult,
    *,
    source_id: str,
    source_name: str,
    date: str,
    source_file: str,
) -> DenUpdate:
    """``DenUpdate`` для создания нового файла: все цены — ``added``."""
    text = format_new_draft(
        result,
        source_id=source_id,
        source_name=source_name,
        date=date,
        source_file=source_file,
    )
    return DenUpdate(
        text=text,
        added=[Change("added", imported) for imported in result.prices],
        updated=[],
        unchanged=[],
        warnings=[],
    )


# --- merge существующего .den -------------------------------------------------


@dataclass(frozen=True)
class _PriceLine:
    """Строка ``price`` существующего .den: индекс (с 0), токены, item/source."""

    idx: int
    tokens: list[Token]
    item: str
    source: str
    money: Money
    unit: Unit


def _scan_existing(lines: list[str]) -> tuple[list[_PriceLine], dict[str, int]]:
    """Находит строки ``price`` и объявления ``source`` в существующем .den."""
    price_lines: list[_PriceLine] = []
    source_lines: dict[str, int] = {}
    for idx, raw in enumerate(lines):
        tokens = tokenize_line(raw, idx + 1)
        if not tokens or tokens[0].kind != "IDENT":
            continue
        head = tokens[0].text
        if head == "source" and len(tokens) >= 2 and tokens[1].kind == "IDENT":
            source_lines.setdefault(tokens[1].text, idx)
        elif (
            head == "price"
            and len(tokens) == 7
            and tokens[1].kind == "IDENT"
            and tokens[2].kind == "NUMBER"
            and tokens[3].kind == "IDENT"
            and tokens[3].text == "per"
            and tokens[4].kind == "IDENT"
            and tokens[5].kind == "IDENT"
            and tokens[5].text == "from"
            and tokens[6].kind == "IDENT"
        ):
            price_lines.append(
                _PriceLine(
                    idx=idx,
                    tokens=tokens,
                    item=tokens[1].text,
                    source=tokens[6].text,
                    money=Money.parse(tokens[2].text),
                    unit=Unit.parse(tokens[4].text),
                )
            )
    return price_lines, source_lines


def _replace_price_tokens(
    raw: str, tokens: list[Token], new_money: Money, new_unit: Unit
) -> str:
    """Заменяет money и unit в строке ``price``, сохраняя отступы и комментарий."""
    money_token, unit_token = tokens[2], tokens[4]
    money_start = money_token.column - 1
    money_end = money_start + len(money_token.text)
    unit_start = unit_token.column - 1
    unit_end = unit_start + len(unit_token.text)
    return (
        raw[:money_start]
        + str(new_money)
        + raw[money_end:unit_start]
        + new_unit.value
        + raw[unit_end:]
    )


def _source_insert_position(lines: list[str], source_lines: dict[str, int]) -> int:
    """Куда вставить новое ``source``: после последнего ``source`` либо перед
    первым утверждением файла (после шапки комментариев)."""
    if source_lines:
        return max(source_lines.values()) + 1
    for idx, raw in enumerate(lines):
        stripped = raw.strip()
        if not stripped or stripped.startswith("#"):
            continue
        return idx
    return len(lines)


def _apply_insertions(
    lines: list[str], insertions: dict[int, list[str]], eol: str
) -> list[str]:
    """Вставляет блоки строк по индексам (снизу вверх), чинит перевод строки."""
    out = list(lines)
    for idx in sorted(insertions, reverse=True):
        block = insertions[idx]
        if idx > 0 and not out[idx - 1].endswith(("\n", "\r")):
            out[idx - 1] = out[idx - 1] + eol
        out[idx:idx] = block
    return out


def plan_merge(
    existing_text: str,
    result: ImportResult,
    *,
    source_id: str,
    source_name: str,
    date: str,
    mode: str = "merge",
) -> DenUpdate:
    """План обновления существующего .den по ``result`` (``mode``: merge / add-only).

    В режиме ``merge`` строки ``price`` импортированных item для ``source_id``
    обновляются на месте (money и unit), новые item дописываются в конец блока
    ``price``; norm/yield/rule/round/check/комментарии и прочие ``price`` не
    трогаются. В ``add-only`` существующие ``price`` (тот же item и source)
    остаются как есть и попадают в ``unchanged``. Если объявления ``source_id``
    нет и есть что добавить — оно вставляется после последнего ``source``.
    Строки ``alias`` существующего .den применяются к строкам прайса
    (``apply_aliases``) и остаются в файле как есть (не дублируются). Новые
    ``price``, не попавшие в alias, получают предупреждение «новый item: ...».
    Файл не пишется: возвращается ``DenUpdate`` с новым текстом.
    """
    if mode not in ("merge", "add-only"):
        raise DenarImportError(f"неизвестный режим импорта {mode!r}")
    bom = ""
    text = existing_text
    if text.startswith("\ufeff"):
        bom = "\ufeff"
        text = text[1:]
    try:
        program = parse(text)
    except DenarSyntaxError as exc:
        raise DenarImportError(f"существующий .den не разбирается: {exc}") from None
    if program.aliases:
        result = apply_aliases(result, program.aliases_by_original)
    eol = "\r\n" if "\r\n" in text else "\n"
    lines = text.splitlines(keepends=True)
    price_lines, source_lines = _scan_existing(lines)

    warnings: list[str] = []
    source_exists = source_id in source_lines
    if source_exists:
        warnings.append(
            f"source {source_id!r} уже объявлен (строка "
            f"{source_lines[source_id] + 1}): существующее название и дата "
            "сохранены, новые price ссылаются на него"
        )

    added: list[Change] = []
    updated: list[Change] = []
    unchanged: list[Change] = []
    new_lines = list(lines)

    for imported in result.prices:
        matches = [
            rec
            for rec in price_lines
            if rec.item == imported.item_slug and rec.source == source_id
        ]
        if not matches:
            added.append(Change("added", imported))
            continue
        first = matches[0]
        same_values = all(
            rec.money == imported.price and rec.unit == imported.unit
            for rec in matches
        )
        if mode == "add-only" or same_values:
            unchanged.append(
                Change("unchanged", imported, first.idx + 1, first.money, first.unit)
            )
            continue
        for rec in matches:
            if rec.money == imported.price and rec.unit == imported.unit:
                continue
            new_lines[rec.idx] = _replace_price_tokens(
                new_lines[rec.idx], rec.tokens, imported.price, imported.unit
            )
        updated.append(
            Change("updated", imported, first.idx + 1, first.money, first.unit)
        )

    for change in added:
        imported = change.imported
        if imported.via_alias:
            continue
        warnings.append(
            f"новый item: {imported.item_slug} (оригинал: "
            f'"{_comment_text(imported.item_original)}"), проверьте, не дубль ли'
        )

    insertions: dict[int, list[str]] = {}
    if added:
        same_source = [rec for rec in price_lines if rec.source == source_id]
        block_prices = [change.imported for change in added]
        item_width, unit_width = _widths(
            block_prices,
            extra_items={rec.item for rec in same_source},
            extra_units={rec.unit.value for rec in same_source},
        )
        block = _format_price_lines(
            block_prices,
            source_id=source_id,
            item_width=item_width,
            unit_width=unit_width,
            eol=eol,
        )
        source_pos: int | None = None
        if not source_exists:
            source_pos = _source_insert_position(lines, source_lines)
            insertions.setdefault(source_pos, []).append(
                f'source {source_id} "{source_name}" date "{date}"{eol}'
            )
        if same_source:
            pos = max(rec.idx for rec in same_source) + 1
            insertions.setdefault(pos, []).extend(block)
        elif price_lines:
            pos = max(rec.idx for rec in price_lines) + 1
            insertions.setdefault(pos, []).append(eol)
            insertions[pos].extend(block)
        else:
            # в файле нет ни одной строки price
            if source_pos is not None:
                pos = source_pos
            elif source_lines:
                pos = max(source_lines.values()) + 1
            else:
                pos = len(lines)
            insertions.setdefault(pos, []).append(eol)
            insertions[pos].extend(block)

    final_lines = _apply_insertions(new_lines, insertions, eol)
    return DenUpdate(
        text=bom + "".join(final_lines),
        added=added,
        updated=updated,
        unchanged=unchanged,
        warnings=warnings,
    )


# --- вывод и CLI -------------------------------------------------------------


def format_import_summary(
    result: ImportResult,
    update: DenUpdate,
    *,
    source_file: str,
    out_path: str | Path,
    source_id: str,
    source_name: str,
    date: str,
    created: bool,
    dry_run: bool,
    mode: str = "merge",
) -> str:
    """Текст в stdout: импортировано, пропущено (+ причины и сырые значения),
    предупреждения, состояние файла и сводка added/updated/unchanged."""
    lines = [
        f"Импорт прайса: {source_file}",
        f'Источник: {source_id} — "{source_name}" (date {date})',
        f"Импортировано: {result.imported_count} из {result.total_rows}",
        f"Пропущено: {result.skipped_count}",
    ]
    for skipped in result.skipped:
        raw = json.dumps(list(skipped.raw_values), ensure_ascii=False)
        lines.append(f"  строка {skipped.row_no}: {skipped.reason} | {raw}")
    for warning in update.warnings:
        lines.append(f"Внимание: {warning}")
    if dry_run:
        lines.append("Режим: dry-run (файл не изменён)")
        prefix = "Будет создан: " if created else "Будет обновлён: "
        lines.append(prefix + str(out_path))
    elif created:
        lines.append(f"Создан черновик: {out_path}")
    else:
        lines.append(f"Режим: {mode}")
        lines.append(f"Обновлён: {out_path}")
    lines.append(f"Добавлено price: {len(update.added)}")
    lines.append(f"Обновлено price: {len(update.updated)}")
    for change in update.updated:
        lines.append(
            f"  {change.imported.item_slug}: {change.old_money} per "
            f"{change.old_unit.value} → {change.imported.price} per "
            f"{change.imported.unit.value} (строка {change.line_no})"
        )
    lines.append(f"Без изменений: {len(update.unchanged)}")
    return "\n".join(lines) + "\n"


def build_arg_parser(prog: str | None = None) -> argparse.ArgumentParser:
    """Аргументы CLI импорта прайса в черновик .den.

    ``prog`` — имя программы в справке и ошибках; по умолчанию
    ``python -m denar.import_prices`` (единая команда ``denar import``
    передаёт своё).
    """
    parser = argparse.ArgumentParser(
        prog=prog or "python -m denar.import_prices",
        description=(
            "Импорт прайса Excel/CSV/PDF (.csv, .xlsx, .pdf с текстовым слоем "
            "или скан с --ocr) в черновик .den: создание или обновление price "
            "(merge / add-only / dry-run)."
        ),
    )
    parser.add_argument(
        "path",
        help="файл прайса (.csv, .xlsx или .pdf с текстовым слоем; скан — с --ocr)",
    )
    parser.add_argument(
        "--source", required=True, metavar="ID", help="id источника цен (market3)"
    )
    parser.add_argument(
        "--out",
        required=True,
        metavar="FILE",
        help="файл .den (создаётся или обновляется)",
    )
    parser.add_argument(
        "--name",
        default=None,
        help='название source (по умолчанию "Прайс из <файл>")',
    )
    parser.add_argument(
        "--date", default=None, help="дата прайса YYYY-MM-DD (по умолчанию сегодня)"
    )
    parser.add_argument(
        "--sheet",
        default=None,
        help="лист .xlsx (по умолчанию активный; для .pdf не используется)",
    )
    parser.add_argument(
        "--item-col", type=int, default=None, help="номер колонки item (с 1)"
    )
    parser.add_argument(
        "--price-col", type=int, default=None, help="номер колонки цены (с 1)"
    )
    parser.add_argument(
        "--unit-col", type=int, default=None, help="номер колонки единицы (с 1)"
    )
    parser.add_argument(
        "--skip-rows",
        type=int,
        default=0,
        help="пропустить первые N строк таблицы (например, заголовок)",
    )
    parser.add_argument(
        "--merge",
        action="store_true",
        help="обновить существующие price и добавить новые "
        "(по умолчанию для существующего --out)",
    )
    parser.add_argument(
        "--add-only",
        action="store_true",
        help="добавить только новые item; существующие price не трогать",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="показать план изменений (added/updated/unchanged/skipped), "
        "файл не писать",
    )
    parser.add_argument(
        "--ocr",
        action="store_true",
        help="PDF: распознавать страницы-сканы (Tesseract через tesserocr; "
        "нужны pypdfium2 и данные Tesseract rus/eng)",
    )
    parser.add_argument(
        "--ocr-lang",
        default=None,
        metavar="LANG",
        help="языки Tesseract для --ocr (rus, eng, rus+eng; по умолчанию — "
        "установленные из rus/eng); только вместе с --ocr",
    )
    return parser


def _emit(text: str) -> None:
    """Пишет текст в stdout; при узкой кодировке пайпа переключает её на UTF-8."""
    try:
        sys.stdout.write(text)
    except UnicodeEncodeError:
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stdout.write(text)
    sys.stdout.flush()


#: Ошибки, которые CLI печатает в stderr и завершает с кодом 1.
_CLI_ERRORS = (
    DenarImportError,
    DenarSyntaxError,
    OSError,
    UnicodeDecodeError,
)

#: Сообщение stdout для PDF-скана (нет текстового слоя, --ocr не задан).
PDF_SCAN_MESSAGE = "PDF без текстового слоя, нужен OCR (повторите с --ocr)"

#: Сообщение stdout, когда --ocr не распознал текст ни на одной странице.
PDF_OCR_EMPTY_MESSAGE = "PDF: OCR не распознал текст ни на одной странице"


def _scan_message(result: ImportResult) -> str | None:
    """Сообщение stdout для PDF, не давшего ни одной цены, или ``None``.

    ``PDF_SCAN_MESSAGE`` — все пропуски — страницы без текстового слоя (скан,
    OCR не запрошен); ``PDF_OCR_EMPTY_MESSAGE`` — OCR запускался, но текста не
    распознал ни на одной странице. В обоих случаях CLI печатает только это
    сообщение, завершает работу с кодом 2 и не пишет/не меняет файл.
    """
    if result.imported_count or not result.skipped_count:
        return None
    reasons = {row.reason for row in result.skipped}
    if reasons == {PDF_NO_TEXT_REASON}:
        return PDF_SCAN_MESSAGE
    if reasons == {PDF_OCR_EMPTY_REASON}:
        return PDF_OCR_EMPTY_MESSAGE
    return None


def main(argv: list[str] | None = None, *, prog: str | None = None) -> int:
    """CLI: импорт прайса в .den; коды возврата 0 / 2 (есть пропуски) / 1 (ошибка).

    Вызывается как ``python -m denar.import_prices ...`` и как ``denar import ...``
    (единая команда передаёт ``prog="denar import"``).
    """
    setup_console()
    args = build_arg_parser(prog).parse_args(argv)
    selected = [
        name
        for name, flag in (
            ("--merge", args.merge),
            ("--add-only", args.add_only),
            ("--dry-run", args.dry_run),
        )
        if flag
    ]
    if len(selected) > 1:
        print(
            f"Ошибка: режимы взаимоисключающие: заданы {' и '.join(selected)} — "
            "выберите один",
            file=sys.stderr,
        )
        return 1
    if args.ocr_lang is not None and not args.ocr:
        print(
            "Ошибка: --ocr-lang задан без --ocr — добавьте --ocr",
            file=sys.stderr,
        )
        return 1
    is_pdf = Path(args.path).suffix.lower() == ".pdf"
    if args.ocr and not is_pdf:
        print(
            f"Ошибка: --ocr применим только к .pdf, получено: {args.path}",
            file=sys.stderr,
        )
        return 1
    date = args.date or datetime.date.today().isoformat()
    source_file = Path(args.path).name
    source_name = args.name if args.name is not None else f"Прайс из {source_file}"
    out_path = Path(args.out)
    mode = "add-only" if args.add_only else "merge"
    try:
        import_kwargs = dict(
            source_id=args.source,
            source_name=source_name,
            date=date,
            item_col=args.item_col,
            price_col=args.price_col,
            unit_col=args.unit_col,
            skip_rows=args.skip_rows,
        )
        if is_pdf:
            result = import_pdf(
                args.path,
                ocr=args.ocr,
                ocr_lang=args.ocr_lang,
                **import_kwargs,
            )
        else:
            result = import_table(args.path, sheet=args.sheet, **import_kwargs)
        message = _scan_message(result)
        if message is not None:
            # Скан без OCR или OCR без текста: ничего не пишем, код 2.
            _emit(message + "\n")
            return 2
        created = not out_path.exists()
        if created:
            update = new_draft_update(
                result,
                source_id=args.source,
                source_name=source_name,
                date=date,
                source_file=source_file,
            )
        else:
            existing_text = out_path.read_text(encoding="utf-8")
            update = plan_merge(
                existing_text,
                result,
                source_id=args.source,
                source_name=source_name,
                date=date,
                mode=mode,
            )
        try:
            parse(update.text)
        except DenarSyntaxError as exc:
            raise DenarImportError(f"сгенерированный .den не разбирается: {exc}") from None
        summary = format_import_summary(
            result,
            update,
            source_file=source_file,
            out_path=args.out,
            source_id=args.source,
            source_name=source_name,
            date=date,
            created=created,
            dry_run=args.dry_run,
            mode=mode,
        )
        if not args.dry_run:
            if not out_path.parent.exists():
                out_path.parent.mkdir(parents=True, exist_ok=True)
            with out_path.open("w", encoding="utf-8", newline="") as handle:
                handle.write(update.text)
    except _CLI_ERRORS as exc:
        print(f"Ошибка: {exc}", file=sys.stderr)
        return 1
    _emit(summary)
    return 2 if result.skipped_count else 0


if __name__ == "__main__":  # pragma: no cover - запуск как модуля
    sys.exit(main())



