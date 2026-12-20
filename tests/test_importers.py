"""Тесты импорта прайсов Excel/CSV (шаг 8): importers, import_prices, CLI."""

import re
from pathlib import Path

import pytest

from denar import importers
from denar.import_prices import (
    format_new_draft,
    main,
    new_draft_update,
    plan_merge,
)
from denar.importers import (
    PDF_NO_TEXT_REASON,
    PDF_OCR_EMPTY_REASON,
    DenarImportError,
    ImportResult,
    apply_aliases,
    detect_csv_delimiter,
    import_pdf,
    import_table,
    normalize_aliases,
    normalize_price_text,
    parse_price_cell,
    resolve_unit,
    slugify,
)
from denar.money import Money
from denar.parser import parse
from denar.units import Unit

#: IDENT из parser.py: буква/подчёркивание в начале, далее буквы/цифры/подчёркивание.
IDENT_RE = re.compile(r"[^\W\d]\w*")

#: Существующий «ручной» .den для тестов merge/add-only/dry-run.
BASE_DEN = (
    "# Ручной файл: правки не должны потеряться\n"
    'source market3 "Старый рынок" date "2026-01-01"\n'
    "\n"
    'price flour 45,90 per kg from market3   # "Flour (мука)", строка 3\n'
    'price beef 520,00 per kg from market3   # "Beef"\n'
    'price sugar 80,00 per kg from market3   # ручная цена, в прайсе её нет\n'
    "\n"
    "yield borsch 10 portion\n"
    "norm borsch flour 0,02 kg per portion\n"
    "norm borsch beef 0,15 kg per portion\n"
    "norm borsch sugar 0,01 kg per portion\n"
    "rule borsch = sum(flour, beef, sugar)\n"
    "round borsch 2\n"
    'check borsch <= 130,00 "Себестоимость порции борща не должна превышать 130 руб"\n'
)

#: Тот же файл + словарь alias (шаг 9): «Мука в/с» -> flour, «Соль» -> salt.
ALIAS_DEN = BASE_DEN.replace(
    "# Ручной файл: правки не должны потеряться\n",
    "# Ручной файл: правки не должны потеряться\n"
    'alias "Мука в/с" = flour\n'
    'alias "Соль" = salt\n',
    1,
)


def csv_file(tmp_path: Path, name: str, text: str, encoding: str = "utf-8") -> Path:
    """Пишет CSV заданной кодировкой (``utf-8``, ``utf-8-sig``, ``cp1251``)."""
    path = tmp_path / name
    path.write_bytes(text.encode(encoding))
    return path


def xlsx_file(path: Path, rows, sheet_title: str = "Лист1") -> Path:
    """Создаёт .xlsx через openpyxl (фикстура прайса)."""
    openpyxl = pytest.importorskip("openpyxl")
    workbook = openpyxl.Workbook()
    worksheet = workbook.active
    worksheet.title = sheet_title
    for row in rows:
        worksheet.append(row)
    workbook.save(path)
    return path


#: Шрифты с кириллицей для reportlab-фикстур PDF (берётся первый найденный).
_PDF_FONT_CANDIDATES = (
    r"C:\Windows\Fonts\arial.ttf",
    r"C:\Windows\Fonts\tahoma.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/Library/Fonts/Arial.ttf",
)


def _pdf_font() -> str:
    """Регистрирует в reportlab TTF-шрифт с кириллицей; нет шрифта — skip."""
    pdfmetrics = pytest.importorskip("reportlab.pdfbase.pdfmetrics")
    ttfonts = pytest.importorskip("reportlab.pdfbase.ttfonts")
    reportlab_dir = Path(pytest.importorskip("reportlab").__file__).parent
    candidates = list(_PDF_FONT_CANDIDATES) + [
        str(reportlab_dir / "fonts" / "Vera.ttf")
    ]
    for candidate in candidates:
        if not Path(candidate).exists():
            continue
        try:
            pdfmetrics.registerFont(ttfonts.TTFont("DenarTestFont", candidate))
        except Exception:  # noqa: BLE001 - шрифт не подошёл, пробуем следующий
            continue
        return "DenarTestFont"
    pytest.skip("нет TTF-шрифта с кириллицей для reportlab-фикстур PDF")


def pdf_table_file(
    path: Path,
    rows,
    *,
    grid: bool = True,
    title: str = "Прайс-лист (тест)",
) -> Path:
    """Создаёт PDF-фикстуру (reportlab): заголовок + таблица (с сеткой или без).

    С сеткой pdfplumber извлекает таблицу через ``extract_tables()``; без сетки
    таблиц нет — импортёр работает через text-эвристику. ``title=""`` убирает
    строку заголовка (для сверки номеров строк text-эвристики).
    """
    platypus = pytest.importorskip("reportlab.platypus")
    pagesizes = pytest.importorskip("reportlab.lib.pagesizes")
    styles = pytest.importorskip("reportlab.lib.styles")
    font = _pdf_font()
    style = [
        ("FONTNAME", (0, 0), (-1, -1), font),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
    ]
    if grid:
        style.append(("GRID", (0, 0), (-1, -1), 0.5, "black"))
    story = []
    if title:
        story.append(
            platypus.Paragraph(
                title,
                styles.ParagraphStyle("DenarTest", fontName=font, fontSize=10),
            )
        )
        story.append(platypus.Spacer(1, 6))
    story.append(platypus.Table(rows, style=platypus.TableStyle(style)))
    document = platypus.SimpleDocTemplate(str(path), pagesize=pagesizes.A4)
    document.build(story)
    return path


def pdf_canvas_file(path: Path, pages) -> Path:
    """Создаёт PDF из «страниц» через canvas: страница — список строк или None.

    ``None`` — страница-«скан»: прямоугольник без текстового слоя. Строки
    рисуются TTF-шрифтом с кириллицей, линий-сетки нет (text-эвристика).
    """
    canvas_module = pytest.importorskip("reportlab.pdfgen.canvas")
    font = _pdf_font()
    canvas = canvas_module.Canvas(str(path))
    for lines in pages:
        if lines is None:
            canvas.rect(50, 650, 300, 100, stroke=0, fill=1)
        else:
            canvas.setFont(font, 10)
            y = 800
            for line in lines:
                canvas.drawString(40, y, line)
                y -= 14
        canvas.showPage()
    canvas.save()
    return path


def pdf_scan_file(path: Path, rows, *, dpi: int = 300) -> Path:
    """Создаёт PDF-скан: только картинка, без текстового слоя.

    Таблица рисуется reportlab (``pdf_table_file``, без заголовка — чтобы
    OCR-строки начинались прямо с таблицы), затем страница рендерится в
    ``dpi`` (``render_pdf_page``) и сохраняется как PDF-картинка: у результата
    ``page.extract_text()`` пуст — для импортёра это страница-скан.
    """
    pytest.importorskip("pypdfium2")
    pytest.importorskip("PIL")
    source = pdf_table_file(
        path.with_name(path.stem + ".source.pdf"), rows, title=""
    )
    image = importers.render_pdf_page(source, 1, dpi=dpi)
    image.save(path, "PDF", resolution=dpi)
    source.unlink()
    return path


#: Слова «как от Tesseract» для строк прайса (bbox в пикселях рендера):
#: «Мука в/с  60,00  КГ» и «Соль  18,00  КГ» (см. прогон на sample_price.pdf).
OCR_ITEM_WORDS = (
    importers.OcrWord("Мука", 254, 333, 383, 387, 96.0),
    importers.OcrWord("в/с", 406, 332, 478, 375, 96.0),
    importers.OcrWord("60,00", 1253, 333, 1394, 383, 95.3),
    importers.OcrWord("КГ", 1671, 344, 1714, 375, 93.6),
    importers.OcrWord("Соль", 253, 449, 387, 492, 95.0),
    importers.OcrWord("18,00", 1257, 449, 1394, 499, 93.7),
    importers.OcrWord("КГ", 1671, 461, 1714, 491, 91.8),
)

#: Те же слова + строка-заголовок; ``|`` — шум от линий сетки скана.
OCR_FAKE_WORDS = (
    importers.OcrWord("Наименование", 255, 216, 653, 259, 96.7),
    importers.OcrWord("|", 1276, 210, 1296, 290, 96.3),
    importers.OcrWord("Цена", 1255, 216, 1388, 270, 96.0),
    importers.OcrWord("Ед", 1672, 216, 1738, 266, 95.5),
    *OCR_ITEM_WORDS,
)


def fake_ocr_engine(words, calls=None):
    """OCR-движок-заглушка для тестов: ``image -> list[OcrWord]``."""

    def engine(image):
        if calls is not None:
            calls.append(image)
        return list(words)

    return engine


#: Интеграционные OCR-тесты идут только там, где есть tesserocr, pypdfium2 и
#: данные Tesseract (rus.traineddata/eng.traineddata).
requires_tesseract = pytest.mark.skipif(
    not importers.ocr_available(),
    reason="нет tesserocr + pypdfium2 + данных Tesseract — OCR-тест пропущен",
)


@pytest.fixture(scope="module")
def ocr_scan_pdf(tmp_path_factory):
    """Скан прайса (только картинка) для интеграционных OCR-тестов."""
    path = tmp_path_factory.mktemp("ocr_scan") / "scan.pdf"
    return pdf_scan_file(
        path,
        [
            ["Наименование", "Цена", "Ед"],
            ["Мука в/с", "60,00", "кг"],
            ["Соль", "18,00", "кг"],
        ],
    )


class TestMoneyNormalization:
    @pytest.mark.parametrize(
        ("raw", "expected"),
        [
            ("45,90", "45,90"),
            ("45.90", "45,90"),
            ("45.9", "45,9"),
            ("1 234,56", "1234,56"),
            ("1\u00a0234,56", "1234,56"),
            ("45,90 руб", "45,90"),
            ("45.90 RUB", "45,90"),
            ("45,90 руб/кг", "45,90"),
            ("52", "52"),
            (" 45,90 ", "45,90"),
        ],
    )
    def test_normalize_valid(self, raw, expected):
        assert normalize_price_text(raw) == expected

    @pytest.mark.parametrize(
        "raw",
        ["", "   ", "abc", "руб", "45,907", "45,90.5", "12,3,4", "45,90 10", "-"],
    )
    def test_normalize_invalid(self, raw):
        assert normalize_price_text(raw) is None

    @pytest.mark.parametrize(
        ("raw", "expected"),
        [
            ("45,90", Money(4590)),
            ("45.90", Money(4590)),
            ("1 234,56", Money(123456)),
            ("45,90 руб", Money(4590)),
            ("52", Money(5200)),
        ],
    )
    def test_parse_price_cell(self, raw, expected):
        normalized, money = parse_price_cell(raw)
        assert money == expected
        assert Money.parse(normalized) == expected

    def test_parse_price_cell_invalid(self):
        with pytest.raises(ValueError):
            parse_price_cell("дорого")


class TestUnitAliases:
    @pytest.mark.parametrize(
        ("raw", "unit", "multiplier"),
        [
            ("кг", Unit.KG, 1),
            ("Кг", Unit.KG, 1),
            ("кг.", Unit.KG, 1),
            ("Кг.", Unit.KG, 1),
            ("килограмм", Unit.KG, 1),
            ("kg", Unit.KG, 1),
            ("KG", Unit.KG, 1),
            ("г", Unit.KG, 1000),
            ("г.", Unit.KG, 1000),
            ("Г.", Unit.KG, 1000),
            ("гр", Unit.KG, 1000),
            ("л", Unit.L, 1),
            ("л.", Unit.L, 1),
            ("Л.", Unit.L, 1),
            ("литр", Unit.L, 1),
            ("l", Unit.L, 1),
            ("мл", Unit.L, 1000),
            ("шт", Unit.PCS, 1),
            ("шт.", Unit.PCS, 1),
            ("ШТ.", Unit.PCS, 1),
            ("штука", Unit.PCS, 1),
            ("штуки", Unit.PCS, 1),
            ("Штуки", Unit.PCS, 1),
            ("pcs", Unit.PCS, 1),
        ],
    )
    def test_alias_resolves(self, raw, unit, multiplier):
        assert resolve_unit(raw) == (unit, multiplier)

    def test_dotted_units_and_shtuki_in_csv(self, tmp_path):
        path = csv_file(
            tmp_path,
            "price.csv",
            "Товар;Цена;Ед\n"
            "Яйца;7,90;шт.\n"
            "Хлеб;30,00;штуки\n"
            "Специи;12,50;г.\n"
            "Молоко;90,00;л.\n"
            "Говядина;520,00;кг.\n"
            "Сахар;80,00;упак\n",
        )
        result = import_table(path, source_id="market3", skip_rows=1)
        assert [
            (p.item_slug, p.price, p.unit, p.raw_unit) for p in result.prices
        ] == [
            ("yaytsa", Money(790), Unit.PCS, "шт."),
            ("khleb", Money(3000), Unit.PCS, "штуки"),
            ("spetsii", Money(1_250_000), Unit.KG, "г."),
            ("moloko", Money(9000), Unit.L, "л."),
            ("govyadina", Money(52000), Unit.KG, "кг."),
        ]
        assert result.imported_count == 5
        assert result.skipped == [
            importers.SkippedRow(
                7, "неизвестная единица: упак", ("Сахар", "80,00", "упак")
            )
        ]

    @pytest.mark.parametrize("raw", ["упак", "пачка", "тонна", "", "   "])
    def test_unknown_alias(self, raw):
        assert resolve_unit(raw) is None


class TestSlugify:
    def test_cyrillic_to_ascii_slug(self):
        assert slugify("Мука пшеничная в/с 1 кг") == "muka_pshenichnaya_v_s_1_kg"

    @pytest.mark.parametrize(
        ("raw", "expected"),
        [
            ("Говядина (кг)", "govyadina_kg"),
            ("Ёлка", "elka"),
            ("Щи", "shchi"),
            ("  Молоко  ", "moloko"),
            ("1 кг", "i_1_kg"),
            ("!!!", "item"),
            ("Beef", "beef"),
            ("Flour_2", "flour_2"),
        ],
    )
    def test_slug_cases(self, raw, expected):
        assert slugify(raw) == expected

    @pytest.mark.parametrize(
        "raw", ["Мука в/с 1 кг", "Яйца", "1 кг", "!!!", "Сахар-песок"]
    )
    def test_slug_is_ascii_ident(self, raw):
        slug = slugify(raw)
        assert slug.isascii()
        assert slug == slug.lower()
        assert "__" not in slug
        assert IDENT_RE.fullmatch(slug) is not None

    def test_slugify_requires_str(self):
        with pytest.raises(DenarImportError):
            slugify(None)


class TestCsvReading:
    @pytest.mark.parametrize(
        ("header", "row", "raw_price"),
        [
            ("Наименование;Цена;Ед", "Говядина;520,00;кг", "520,00"),
            # в CSV с запятой-разделителем дробь пишется через точку...
            ("Наименование,Цена,Ед", "Говядина,520.00,кг", "520.00"),
            # ...или в кавычках
            ("Наименование,Цена,Ед", 'Говядина,"520,00",кг', "520,00"),
        ],
    )
    def test_both_delimiters_parse(self, tmp_path, header, row, raw_price):
        path = csv_file(tmp_path, "price.csv", f"{header}\n{row}\n")
        result = import_table(path, source_id="market3", skip_rows=1)
        assert result.imported_count == 1
        assert result.skipped_count == 0
        imported = result.prices[0]
        assert imported.item_slug == "govyadina"
        assert imported.item_original == "Говядина"
        assert imported.price == Money(52000)
        assert imported.unit is Unit.KG
        assert imported.row_no == 2
        assert imported.raw_price == raw_price
        assert imported.raw_unit == "кг"

    def test_detect_delimiter(self):
        assert detect_csv_delimiter("a;b;c\n1;2;3\n") == ";"
        assert detect_csv_delimiter("a,b,c\n1,2,3\n") == ","
        assert detect_csv_delimiter('"a;b",c\n1,2\n') == ","
        assert detect_csv_delimiter("одно поле\n") == ","
        assert detect_csv_delimiter("a\tb\tc\n1\t2\t3\n") == "\t"
        assert detect_csv_delimiter("Наименование\tЦена\tЕд\n") == "\t"
        assert detect_csv_delimiter("Таблица;с ; и \t табуляцией\n") == ";"

    @pytest.mark.parametrize("encoding", ["utf-8", "utf-8-sig", "cp1251"])
    def test_encodings(self, tmp_path, encoding):
        text = "Товар;Цена;Ед\nМолоко;90,50;л\n"
        path = csv_file(tmp_path, "price.csv", text, encoding=encoding)
        result = import_table(path, source_id="market3", skip_rows=1)
        assert [p.item_slug for p in result.prices] == ["moloko"]
        assert result.prices[0].price == Money(9050)

    def test_txt_with_semicolon(self, tmp_path):
        path = tmp_path / "price.txt"
        path.write_text("Наименование;Цена;Ед\nМука в/с;60,00;кг\n", encoding="utf-8")
        result = import_table(path, source_id="market3", skip_rows=1)
        assert result.imported_count == 1
        assert result.skipped_count == 0
        imported = result.prices[0]
        assert imported.item_slug == "muka_v_s"
        assert imported.price == Money(6000)
        assert imported.unit is Unit.KG
        assert imported.row_no == 2

    def test_txt_with_commas(self, tmp_path):
        path = tmp_path / "price.txt"
        path.write_text("Наименование,Цена,Ед\nГовядина,520.00,кг\n", encoding="utf-8")
        result = import_table(path, source_id="market3", skip_rows=1)
        assert [p.item_slug for p in result.prices] == ["govyadina"]
        assert result.prices[0].price == Money(52000)

    def test_tsv_with_tabs(self, tmp_path):
        path = tmp_path / "price.tsv"
        path.write_text("Наименование\tЦена\tЕд\nСахар\t80,00\tкг\n", encoding="utf-8")
        result = import_table(path, source_id="market3", skip_rows=1)
        assert result.imported_count == 1
        assert result.skipped_count == 0
        assert result.prices[0].item_slug == "sakhar"
        assert result.prices[0].price == Money(8000)
        assert result.prices[0].row_no == 2

    def test_garbage_txt_error_mentions_column(self, tmp_path):
        path = tmp_path / "мусор.txt"
        path.write_text("просто текст\nбез таблицы\n", encoding="utf-8")
        with pytest.raises(DenarImportError) as excinfo:
            import_table(path, source_id="market3")
        assert "не удалось определить колонку" in str(excinfo.value)

    def test_missing_file(self, tmp_path):
        with pytest.raises(DenarImportError) as excinfo:
            import_table(tmp_path / "nope.csv", source_id="market3")
        assert "не найден" in str(excinfo.value)

    def test_unsupported_extension(self, tmp_path):
        path = tmp_path / "price.dat"
        path.write_text("a;b;c\n", encoding="utf-8")
        with pytest.raises(DenarImportError) as excinfo:
            import_table(path, source_id="market3")
        message = str(excinfo.value)
        assert ".csv" in message and ".xlsx" in message and ".txt" in message
        assert ".xls" in message  # подсказка про старый формат Excel


class TestXlsxReading:
    def test_xlsx_fixture_parses(self, tmp_path):
        path = xlsx_file(
            tmp_path / "price.xlsx",
            [
                ["Наименование", "Цена", "Ед."],
                ["Говядина", 520, "кг"],
                ["Молоко", 90.5, "л"],
            ],
        )
        result = import_table(path, source_id="market3", skip_rows=1)
        assert result.total_rows == 2
        assert result.skipped_count == 0
        assert [(p.item_slug, p.price, p.unit, p.row_no) for p in result.prices] == [
            ("govyadina", Money(52000), Unit.KG, 2),
            ("moloko", Money(9050), Unit.L, 3),
        ]

    def test_xlsx_named_sheet(self, tmp_path):
        path = xlsx_file(
            tmp_path / "price.xlsx",
            [["Товар", "Цена", "Ед"], ["Сахар", 80, "кг"]],
            sheet_title="Прайс",
        )
        result = import_table(path, source_id="market3", sheet="Прайс", skip_rows=1)
        assert [p.item_slug for p in result.prices] == ["sakhar"]

    def test_xlsx_missing_sheet_lists_available(self, tmp_path):
        path = xlsx_file(tmp_path / "price.xlsx", [["Товар", "Цена", "Ед"]])
        with pytest.raises(DenarImportError) as excinfo:
            import_table(path, source_id="market3", sheet="Нет такого")
        message = str(excinfo.value)
        assert "Нет такого" in message
        assert "Лист1" in message

    def test_xlsx_without_openpyxl(self, tmp_path, monkeypatch):
        path = tmp_path / "price.xlsx"
        path.write_bytes(b"PK\x03\x04")
        monkeypatch.setattr(importers, "openpyxl", None)
        with pytest.raises(DenarImportError) as excinfo:
            import_table(path, source_id="market3")
        message = str(excinfo.value)
        assert "openpyxl" in message
        assert "pip install openpyxl" in message


class TestColumnHeuristics:
    def test_explicit_columns_override_order(self, tmp_path):
        path = csv_file(
            tmp_path,
            "price.csv",
            "Ед;Цена;Наименование\nкг;80,00;Сахар\nл;90,50;Молоко\n",
        )
        result = import_table(
            path, source_id="market3", item_col=3, price_col=2, unit_col=1
        )
        assert [(p.item_slug, p.unit, p.price) for p in result.prices] == [
            ("sakhar", Unit.KG, Money(8000)),
            ("moloko", Unit.L, Money(9050)),
        ]

    def test_price_column_prefers_keyword_цена(self, tmp_path):
        # Две числовые колонки «Норма» и «Цена» с 2 знаками: выбирается «Цена»
        # (в заголовке есть слово «Цена»), строка заголовка пропускается.
        path = csv_file(
            tmp_path,
            "price.csv",
            "Товар;Норма;Цена;Ед\nСахар;0,50;80,00;кг\nСоль;0,10;15,00;кг\n",
        )
        result = import_table(path, source_id="market3")
        assert [p.price for p in result.prices] == [Money(8000), Money(1500)]
        assert result.skipped_count == 1
        assert result.skipped[0].row_no == 1
        assert result.skipped[0].reason == "некорректная цена: 'Цена'"

    def test_missing_unit_column_gives_hint(self, tmp_path):
        path = csv_file(tmp_path, "price.csv", "Товар;Цена\nХлеб;30,00\n")
        with pytest.raises(DenarImportError) as excinfo:
            import_table(path, source_id="market3", skip_rows=1)
        assert "--unit-col" in str(excinfo.value)

    def test_explicit_column_out_of_range(self, tmp_path):
        path = csv_file(tmp_path, "price.csv", "Товар;Цена;Ед\nХлеб;30,00;шт\n")
        with pytest.raises(DenarImportError) as excinfo:
            import_table(path, source_id="market3", item_col=5)
        assert "вне таблицы" in str(excinfo.value)

    def test_explicit_column_not_int(self, tmp_path):
        path = csv_file(tmp_path, "price.csv", "Товар;Цена;Ед\nХлеб;30,00;шт\n")
        with pytest.raises(DenarImportError) as excinfo:
            import_table(path, source_id="market3", item_col="1")
        assert "item_col" in str(excinfo.value)

    def test_empty_table_after_skip(self, tmp_path):
        path = csv_file(tmp_path, "price.csv", "Товар;Цена;Ед\n")
        with pytest.raises(DenarImportError) as excinfo:
            import_table(path, source_id="market3", skip_rows=1)
        assert "нет строк с данными" in str(excinfo.value)


class TestImportTableBehaviour:
    HEADER_CSV = (
        "Наименование;Цена;Ед\nГовядина;520,00;кг\nМолоко;90,00;л\n"
    )

    def test_skip_rows_skips_header(self, tmp_path):
        path = csv_file(tmp_path, "price.csv", self.HEADER_CSV)
        with_header = import_table(path, source_id="market3", skip_rows=1)
        assert with_header.imported_count == 2
        assert with_header.skipped_count == 0
        assert [p.row_no for p in with_header.prices] == [2, 3]
        # без пропуска заголовок не роняет импорт, а становится skipped-строкой
        without_skip = import_table(path, source_id="market3")
        assert [p.row_no for p in without_skip.prices] == [2, 3]
        assert without_skip.skipped_count == 1
        assert without_skip.skipped[0].row_no == 1

    def test_skip_rows_negative(self, tmp_path):
        path = csv_file(tmp_path, "price.csv", "Товар;Цена;Ед\nХлеб;30,00;шт\n")
        with pytest.raises(DenarImportError) as excinfo:
            import_table(path, source_id="market3", skip_rows=-1)
        assert "skip_rows" in str(excinfo.value)

    def test_unit_conversions_gram_ml_pcs(self, tmp_path):
        path = csv_file(
            tmp_path,
            "price.csv",
            "Товар;Цена;Ед\nСпеции;12,50;г\nВода;15;мл\nЯйца;7,90;шт\n",
        )
        result = import_table(path, source_id="market3", skip_rows=1)
        # г/мл -> кг/л: цена за единицу умножается на 1000
        assert [(p.item_slug, p.price, p.unit) for p in result.prices] == [
            ("spetsii", Money(1_250_000), Unit.KG),
            ("voda", Money(1_500_000), Unit.L),
            ("yaytsa", Money(790), Unit.PCS),
        ]

    def test_unknown_unit_skipped_with_reason(self, tmp_path):
        path = csv_file(
            tmp_path,
            "price.csv",
            "Товар;Цена;Ед\nСахар;80,00;упак\nМолоко;90,00;л\n",
        )
        result = import_table(path, source_id="market3", skip_rows=1)
        assert result.imported_count == 1
        assert result.skipped_count == 1
        skipped = result.skipped[0]
        assert skipped.row_no == 2
        assert skipped.reason == "неизвестная единица: упак"
        assert skipped.raw_values == ("Сахар", "80,00", "упак")

    def test_empty_price_skipped_not_crash(self, tmp_path):
        path = csv_file(
            tmp_path,
            "price.csv",
            "Товар;Цена;Ед\nСахар;;кг\nМолоко;90,00;л\n",
        )
        result = import_table(path, source_id="market3", skip_rows=1)
        assert result.imported_count == 1
        assert result.skipped == [
            importers.SkippedRow(2, "пустая цена", ("Сахар", "", "кг"))
        ]

    def test_bad_price_skipped(self, tmp_path):
        path = csv_file(
            tmp_path,
            "price.csv",
            "Товар;Цена;Ед\nСахар;дорого;кг\nМолоко;90,00;л\n",
        )
        result = import_table(path, source_id="market3", skip_rows=1)
        assert result.imported_count == 1
        assert result.skipped[0].reason == "некорректная цена: 'дорого'"

    def test_price_with_rub_tail(self, tmp_path):
        path = csv_file(
            tmp_path,
            "price.csv",
            "Товар;Цена;Ед\nМука;45,90 руб;кг\nКофе;1 234,56 руб;кг\n",
        )
        result = import_table(path, source_id="market3", skip_rows=1)
        assert [p.price for p in result.prices] == [Money(4590), Money(123456)]

    def test_slug_collisions_get_suffix(self, tmp_path):
        path = csv_file(
            tmp_path,
            "price.csv",
            "Товар;Цена;Ед\nМука в/с 1 кг;45,90;кг\nМука в/с 1 кг;48,00;кг\n"
            "Мука в/с 1 кг;49,00;кг\n",
        )
        result = import_table(path, source_id="market3", skip_rows=1)
        assert [p.item_slug for p in result.prices] == [
            "muka_v_s_1_kg",
            "muka_v_s_1_kg_2",
            "muka_v_s_1_kg_3",
        ]
        assert all(p.item_original == "Мука в/с 1 кг" for p in result.prices)

    def test_total_rows_equals_imported_plus_skipped(self, tmp_path):
        path = csv_file(
            tmp_path,
            "price.csv",
            "Товар;Цена;Ед\nСахар;80,00;упак\n\nМолоко;90,00;л\n",
        )
        result = import_table(path, source_id="market3", skip_rows=1)
        assert result.total_rows == 2
        assert result.imported_count == 1
        assert result.skipped_count == 1
        assert result.total_rows == result.imported_count + result.skipped_count

    def test_invalid_source_id_and_date(self, tmp_path):
        path = csv_file(tmp_path, "price.csv", "Товар;Цена;Ед\nСахар;80,00;кг\n")
        with pytest.raises(DenarImportError) as excinfo:
            import_table(path, source_id="market-3", skip_rows=1)
        assert "source" in str(excinfo.value)
        with pytest.raises(DenarImportError) as excinfo:
            import_table(path, source_id="market3", skip_rows=1, date="19.12.2026")
        assert "YYYY-MM-DD" in str(excinfo.value)
        with pytest.raises(DenarImportError):
            import_table(path, source_id="market3", skip_rows=1, date="2026-02-30")


class TestAliases:
    """Шаг 9: словарь соответствий ``оригинал из прайса -> slug``."""

    ALIASES = {"Мука в/с": "flour", "Соль": "salt"}

    def _import(self, tmp_path, text, aliases=None):
        path = csv_file(tmp_path, "price.csv", text)
        return import_table(path, source_id="market3", skip_rows=1, aliases=aliases)

    def test_import_table_uses_alias_slug_and_keeps_original(self, tmp_path):
        result = self._import(
            tmp_path,
            "Товар;Цена;Ед\nМука в/с;60,00;кг\nСоль;18,00;кг\n",
            aliases=self.ALIASES,
        )
        assert [p.item_slug for p in result.prices] == ["flour", "salt"]
        assert [p.item_original for p in result.prices] == ["Мука в/с", "Соль"]
        assert all(p.via_alias for p in result.prices)
        assert [p.price for p in result.prices] == [Money(6000), Money(1800)]

    def test_alias_keys_are_stripped(self, tmp_path):
        result = self._import(
            tmp_path,
            "Товар;Цена;Ед\nМука в/с;60,00;кг\n",
            aliases={"  Мука в/с  ": "flour"},
        )
        assert result.prices[0].item_slug == "flour"
        assert result.prices[0].via_alias is True

    def test_alias_match_is_exact_case_sensitive(self, tmp_path):
        result = self._import(
            tmp_path,
            "Товар;Цена;Ед\nмука в/с;60,00;кг\n",
            aliases=self.ALIASES,
        )
        assert result.prices[0].item_slug == "muka_v_s"
        assert result.prices[0].via_alias is False

    def test_unmatched_rows_keep_autoslug(self, tmp_path):
        result = self._import(
            tmp_path,
            "Товар;Цена;Ед\nМука в/с;60,00;кг\nПерец;400,00;кг\n",
            aliases=self.ALIASES,
        )
        assert [(p.item_slug, p.via_alias) for p in result.prices] == [
            ("flour", True),
            ("perets", False),
        ]

    def test_two_originals_same_slug_get_suffix(self, tmp_path):
        result = self._import(
            tmp_path,
            "Товар;Цена;Ед\nМука в/с;60,00;кг\nМука пшеничная;61,00;кг\n",
            aliases={"Мука в/с": "flour", "Мука пшеничная": "flour"},
        )
        assert [p.item_slug for p in result.prices] == ["flour", "flour_2"]
        assert all(p.via_alias for p in result.prices)

    def test_without_aliases_autoslug_and_no_flag(self, tmp_path):
        result = self._import(tmp_path, "Товар;Цена;Ед\nМука в/с;60,00;кг\n")
        assert result.prices[0].item_slug == "muka_v_s"
        assert result.prices[0].via_alias is False

    def test_invalid_alias_slug_raises(self, tmp_path):
        path = csv_file(tmp_path, "price.csv", "Товар;Цена;Ед\nМука;60,00;кг\n")
        with pytest.raises(DenarImportError) as excinfo:
            import_table(
                path, source_id="market3", skip_rows=1, aliases={"Мука": "bad-slug"}
            )
        assert "alias" in str(excinfo.value)

    def test_normalize_aliases_errors(self):
        with pytest.raises(DenarImportError):
            normalize_aliases({" ": "flour"})
        with pytest.raises(DenarImportError):
            normalize_aliases({"Мука": " "})
        with pytest.raises(DenarImportError):
            normalize_aliases(["Мука", "flour"])
        with pytest.raises(DenarImportError) as excinfo:
            normalize_aliases({" Мука ": "flour", "Мука": "salt"})
        assert "дважды" in str(excinfo.value)
        assert normalize_aliases(None) == {}
        assert normalize_aliases({" Мука ": "flour"}) == {"Мука": "flour"}

    def test_apply_aliases_remaps_autoslugs(self, tmp_path):
        result = self._import(
            tmp_path,
            "Товар;Цена;Ед\nМука в/с;60,00;кг\nПерец;400,00;кг\n",
        )
        assert [p.item_slug for p in result.prices] == ["muka_v_s", "perets"]
        remapped = apply_aliases(result, {"Мука в/с": "flour"})
        assert [(p.item_slug, p.via_alias) for p in remapped.prices] == [
            ("flour", True),
            ("perets", False),
        ]
        assert remapped.prices[0].item_original == "Мука в/с"
        assert remapped.total_rows == result.total_rows == 2
        again = apply_aliases(remapped, {"Мука в/с": "flour"})
        assert again.prices == remapped.prices

    def test_apply_aliases_none_or_empty_returns_same_object(self, tmp_path):
        result = self._import(tmp_path, "Товар;Цена;Ед\nМука в/с;60,00;кг\n")
        assert apply_aliases(result, None) is result
        assert apply_aliases(result, {}) is result

    def test_new_draft_with_alias_round_trips_parser(self, tmp_path):
        result = self._import(
            tmp_path,
            "Товар;Цена;Ед\nМука в/с;60,00;кг\n",
            aliases={"Мука в/с": "flour"},
        )
        update = new_draft_update(
            result,
            source_id="market3",
            source_name="Прайс из price.csv",
            date="2026-12-19",
            source_file="price.csv",
        )
        assert "price flour" in update.text
        assert "muka_v_s" not in update.text
        text = 'alias "Мука в/с" = flour\n' + update.text
        program = parse(text)
        assert program.aliases_by_original == {"Мука в/с": "flour"}
        assert program.prices[0].item == "flour"
        assert program.prices[0].money == Money(6000)


DRAFT_CSV = (
    "Наименование;Цена;Ед\n"
    "Говядина (кг);520,00;кг\n"
    "Мука в/с 1 кг;45,90 руб;кг\n"
    "Молоко;90.00;л\n"
    "Специи;12,50;г\n"
)


class TestNewDraft:
    def _draft(self, tmp_path):
        path = csv_file(tmp_path, "price.csv", DRAFT_CSV)
        result = import_table(path, source_id="market3", date="2026-12-19", skip_rows=1)
        update = new_draft_update(
            result,
            source_id="market3",
            source_name="Прайс из price.csv",
            date="2026-12-19",
            source_file="price.csv",
        )
        return result, update

    def test_header_correspondence_and_original_comments(self, tmp_path):
        _result, update = self._draft(tmp_path)
        lines = update.text.splitlines()
        assert lines[0] == "# Черновик импорта из price.csv (2026-12-19)"
        assert lines[1] == "# Соответствие: slug <-> оригинал"
        for fragment in (
            "#   govyadina_kg <-> Говядина (кг)",
            "#   muka_v_s_1_kg <-> Мука в/с 1 кг",
            "#   moloko <-> Молоко",
            "#   spetsii <-> Специи",
            'source market3 "Прайс из price.csv" date "2026-12-19"',
        ):
            assert fragment in lines
        expected_price_lines = [
            r'^price govyadina_kg\s+520,00 per kg from market3\s+'
            r'# "Говядина \(кг\)", строка 2$',
            r'^price muka_v_s_1_kg\s+45,90 per kg from market3\s+'
            r'# "Мука в/с 1 кг", строка 3$',
            r'^price moloko\s+90,00 per l\s+from market3\s+# "Молоко", строка 4$',
            r'^price spetsii\s+12500,00 per kg from market3\s+'
            r'# "Специи", строка 5$',
        ]
        for pattern in expected_price_lines:
            assert re.search(pattern, update.text, re.M), pattern

    def test_round_trip_draft_parses_with_parser(self, tmp_path):
        result, update = self._draft(tmp_path)
        program = parse(update.text)
        assert len(program.prices) == result.imported_count == 4
        assert update.text.count("\nprice ") == result.imported_count
        by_item = {p.item: p for p in program.prices}
        assert by_item["govyadina_kg"].money == Money(52000)
        assert by_item["muka_v_s_1_kg"].money == Money(4590)
        assert by_item["moloko"].money == Money(9000)
        assert by_item["moloko"].unit is Unit.L
        assert by_item["spetsii"].money == Money(1_250_000)
        assert by_item["spetsii"].unit is Unit.KG
        assert all(p.source == "market3" for p in program.prices)
        source = program.sources_by_id["market3"]
        assert source.title == "Прайс из price.csv"
        assert source.date == "2026-12-19"

    def test_new_draft_update_all_added(self, tmp_path):
        result, update = self._draft(tmp_path)
        assert [c.kind for c in update.added] == ["added"] * 4
        assert [c.imported.item_slug for c in update.added] == [
            "govyadina_kg",
            "muka_v_s_1_kg",
            "moloko",
            "spetsii",
        ]
        assert update.updated == [] and update.unchanged == []
        assert update.warnings == []
        assert format_new_draft(
            result,
            source_id="market3",
            source_name="Прайс из price.csv",
            date="2026-12-19",
            source_file="price.csv",
        ) == update.text


class TestMergePlan:
    MERGE_CSV = "Наименование;Цена;Ед\nFlour;52,00;кг\nSalt;15,00;кг\n"
    ADD_ONLY_CSV = "Наименование;Цена;Ед\nFlour;99,00;кг\nSalt;15,00;кг\n"

    def _result(self, tmp_path, text):
        path = csv_file(tmp_path, "price.csv", text)
        return import_table(path, source_id="market3", skip_rows=1)

    def test_merge_updates_flour_adds_salt_keeps_rest(self, tmp_path):
        result = self._result(tmp_path, self.MERGE_CSV)
        update = plan_merge(
            BASE_DEN,
            result,
            source_id="market3",
            source_name="Новое имя",
            date="2026-01-02",
            mode="merge",
        )
        assert [c.imported.item_slug for c in update.added] == ["salt"]
        assert [c.imported.item_slug for c in update.updated] == ["flour"]
        assert update.unchanged == []
        assert any("уже объявлен" in w for w in update.warnings)
        # новый item без alias: предупреждение о возможном дубле
        assert any("новый item: salt" in w for w in update.warnings)
        text = update.text
        assert (
            'price flour 52,00 per kg from market3   # "Flour (мука)", строка 3'
        ) in text
        # коллизия source: существующее объявление (название/дата) сохранено
        assert 'source market3 "Старый рынок" date "2026-01-01"' in text
        for preserved in (
            "# Ручной файл: правки не должны потеряться",
            'price beef 520,00 per kg from market3   # "Beef"',
            "price sugar 80,00 per kg from market3   # ручная цена, в прайсе её нет",
            "yield borsch 10 portion",
            "norm borsch flour 0,02 kg per portion",
            "rule borsch = sum(flour, beef, sugar)",
            "round borsch 2",
            'check borsch <= 130,00 "Себестоимость порции борща '
            'не должна превышать 130 руб"',
        ):
            assert preserved in text
        program = parse(text)
        assert len(program.prices) == 4
        assert {p.item for p in program.prices} == {"flour", "beef", "sugar", "salt"}
        flour = next(p for p in program.prices if p.item == "flour")
        salt = next(p for p in program.prices if p.item == "salt")
        assert flour.money == Money(5200)
        assert salt.money == Money(1500)
        assert salt.source == "market3"
        lines = text.splitlines()
        salt_idx = next(i for i, l in enumerate(lines) if l.startswith("price salt"))
        yield_idx = lines.index("yield borsch 10 portion")
        assert salt_idx < yield_idx

    def test_add_only_keeps_existing_flour(self, tmp_path):
        result = self._result(tmp_path, self.ADD_ONLY_CSV)
        update = plan_merge(
            BASE_DEN,
            result,
            source_id="market3",
            source_name="Новое имя",
            date="2026-01-02",
            mode="add-only",
        )
        assert update.updated == []
        assert [c.imported.item_slug for c in update.unchanged] == ["flour"]
        assert [c.imported.item_slug for c in update.added] == ["salt"]
        assert "price flour 45,90 per kg from market3" in update.text
        assert "price flour 99,00" not in update.text
        assert "price salt" in update.text
        program = parse(update.text)
        flour = next(p for p in program.prices if p.item == "flour")
        assert flour.money == Money(4590)

    def test_new_source_inserted_after_last_source(self, tmp_path):
        existing = (
            'source market "Рынок" date "2026-01-01"\n'
            "\n"
            "price a 10,00 per kg from market\n"
        )
        result = self._result(tmp_path, "Товар;Цена;Ед\nХлеб;30,00;кг\n")
        update = plan_merge(
            existing,
            result,
            source_id="market3",
            source_name="Прайс из price.csv",
            date="2026-01-05",
        )
        assert not any("уже объявлен" in w for w in update.warnings)
        assert any("новый item: khleb" in w for w in update.warnings)
        lines = update.text.splitlines()
        assert lines[0] == 'source market "Рынок" date "2026-01-01"'
        assert lines[1] == 'source market3 "Прайс из price.csv" date "2026-01-05"'
        assert any(line.startswith("price khleb ") for line in lines)
        program = parse(update.text)
        assert program.sources_by_id["market3"].date == "2026-01-05"
        assert len(program.prices) == 2

    def test_broken_existing_den_raises(self, tmp_path):
        result = self._result(tmp_path, self.MERGE_CSV)
        with pytest.raises(DenarImportError) as excinfo:
            plan_merge(
                'source s "S"\nprice a 1,00 from s\n',
                result,
                source_id="market3",
                source_name="X",
                date="2026-01-02",
            )
        assert "не разбирается" in str(excinfo.value)

    def test_unknown_mode_raises(self, tmp_path):
        result = self._result(tmp_path, self.MERGE_CSV)
        with pytest.raises(DenarImportError):
            plan_merge(
                BASE_DEN,
                result,
                source_id="market3",
                source_name="X",
                date="2026-01-02",
                mode="replace-all",
            )


class TestAliasMerge:
    """Шаг 9: alias из существующего .den при merge / add-only."""

    def _result(self, tmp_path, text, aliases=None):
        path = csv_file(tmp_path, "price.csv", text)
        return import_table(path, source_id="market3", skip_rows=1, aliases=aliases)

    def test_alias_updates_flour_instead_of_new_item(self, tmp_path):
        result = self._result(
            tmp_path, "Товар;Цена;Ед\nМука в/с;60,00;кг\nСоль;18,00;кг\n"
        )
        update = plan_merge(
            ALIAS_DEN,
            result,
            source_id="market3",
            source_name="Прайс из price.csv",
            date="2026-01-02",
        )
        assert [c.imported.item_slug for c in update.updated] == ["flour"]
        assert [c.imported.item_slug for c in update.added] == ["salt"]
        assert "price flour 60,00 per kg from market3" in update.text
        assert "muka_v_s" not in update.text
        # alias из .den сохранены и не продублированы
        assert update.text.count("alias ") == 2
        assert 'alias "Мука в/с" = flour' in update.text
        assert 'alias "Соль" = salt' in update.text
        # оба наименования сработали через alias: «новый item» не пишется
        assert not any("новый item" in w for w in update.warnings)
        program = parse(update.text)
        assert program.aliases_by_original == {"Мука в/с": "flour", "Соль": "salt"}
        assert {p.item for p in program.prices} == {"flour", "beef", "sugar", "salt"}
        flour = next(p for p in program.prices if p.item == "flour")
        assert flour.money == Money(6000)

    def test_add_only_with_alias_keeps_flour_unchanged(self, tmp_path):
        result = self._result(tmp_path, "Товар;Цена;Ед\nМука в/с;99,00;кг\n")
        update = plan_merge(
            ALIAS_DEN,
            result,
            source_id="market3",
            source_name="Прайс из price.csv",
            date="2026-01-02",
            mode="add-only",
        )
        assert update.updated == [] and update.added == []
        assert [c.imported.item_slug for c in update.unchanged] == ["flour"]
        assert "price flour 45,90 per kg from market3" in update.text
        assert "price flour 99,00" not in update.text
        assert not any("новый item" in w for w in update.warnings)

    def test_without_alias_new_item_gets_warning(self, tmp_path):
        result = self._result(tmp_path, "Товар;Цена;Ед\nМука в/с;60,00;кг\n")
        update = plan_merge(
            BASE_DEN,
            result,
            source_id="market3",
            source_name="Прайс из price.csv",
            date="2026-01-02",
        )
        assert [c.imported.item_slug for c in update.added] == ["muka_v_s"]
        assert update.updated == []
        assert (
            'новый item: muka_v_s (оригинал: "Мука в/с"), проверьте, не дубль ли'
            in update.warnings
        )
        assert "price muka_v_s" in update.text
        assert "price flour 45,90 per kg from market3" in update.text

    def test_alias_declared_after_prices_also_applies(self, tmp_path):
        existing = BASE_DEN + 'alias "Мука в/с" = flour\n'
        result = self._result(tmp_path, "Товар;Цена;Ед\nМука в/с;60,00;кг\n")
        update = plan_merge(
            existing,
            result,
            source_id="market3",
            source_name="Прайс из price.csv",
            date="2026-01-02",
        )
        assert [c.imported.item_slug for c in update.updated] == ["flour"]
        assert "muka_v_s" not in update.text
        assert update.text.count("alias ") == 1
        assert parse(update.text).aliases_by_original == {"Мука в/с": "flour"}


class TestCli:
    def _csv(self, tmp_path, text, name="price.csv"):
        return csv_file(tmp_path, name, text)

    def test_cli_creates_draft_exit_0(self, tmp_path, capsys):
        path = self._csv(
            tmp_path,
            "Наименование;Цена;Ед\n"
            "Говядина (кг);520,00;кг\n"
            "Мука в/с 1 кг;45,90 руб;кг\n",
        )
        out = tmp_path / "market3.den"
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--date",
                "2026-12-19",
                "--skip-rows",
                "1",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert captured.err == ""
        assert out.exists()
        program = parse(out.read_text(encoding="utf-8"))
        assert "Импортировано: 2 из 2" in captured.out
        assert f"Импортировано: {len(program.prices)} из 2" in captured.out
        assert "Пропущено: 0" in captured.out
        assert f"Создан черновик: {out}" in captured.out
        assert "Добавлено price: 2" in captured.out
        assert len(program.prices) == 2
        assert [p.item for p in program.prices] == ["govyadina_kg", "muka_v_s_1_kg"]
        source = program.sources_by_id["market3"]
        assert source.title == "Прайс из price.csv"
        assert source.date == "2026-12-19"

    def test_cli_custom_name(self, tmp_path, capsys):
        path = self._csv(tmp_path, "Товар;Цена;Ед\nМолоко;90,00;л\n")
        out = tmp_path / "draft.den"
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--name",
                "Оптовый прайс",
                "--skip-rows",
                "1",
            ]
        )
        capsys.readouterr()
        assert code == 0
        assert 'source market3 "Оптовый прайс"' in out.read_text(encoding="utf-8")

    def test_cli_with_skipped_exit_2_file_created(self, tmp_path, capsys):
        path = self._csv(
            tmp_path,
            "Наименование;Цена;Ед\nСахар;80,00;упак\nМолоко;90,00;л\n",
        )
        out = tmp_path / "draft.den"
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--skip-rows",
                "1",
            ]
        )
        captured = capsys.readouterr()
        assert code == 2
        assert out.exists()
        assert "Импортировано: 1 из 2" in captured.out
        assert "Пропущено: 1" in captured.out
        assert "строка 2: неизвестная единица: упак" in captured.out
        assert '["Сахар", "80,00", "упак"]' in captured.out
        program = parse(out.read_text(encoding="utf-8"))
        assert [p.item for p in program.prices] == ["moloko"]

    def test_cli_merge_updates_flour_and_preserves_rest(self, tmp_path, capsys):
        out = tmp_path / "book.den"
        out.write_text(BASE_DEN, encoding="utf-8")
        path = self._csv(
            tmp_path, "Наименование;Цена;Ед\nFlour;52,00;кг\nSalt;15,00;кг\n"
        )
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--date",
                "2026-01-02",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert "Режим: merge" in captured.out
        assert "Внимание: source 'market3' уже объявлен" in captured.out
        assert "Добавлено price: 1" in captured.out
        assert "Обновлено price: 1" in captured.out
        assert "flour: 45,90 per kg → 52,00 per kg" in captured.out
        text = out.read_text(encoding="utf-8")
        assert "price flour 52,00 per kg from market3" in text
        # ручной price, которого нет в Excel, не удалён
        assert "price sugar 80,00 per kg from market3" in text
        assert "norm borsch flour 0,02 kg per portion" in text
        assert "rule borsch = sum(flour, beef, sugar)" in text
        assert "check borsch <= 130,00" in text
        assert 'source market3 "Старый рынок" date "2026-01-01"' in text
        program = parse(text)
        assert len(program.prices) == 4
        assert len(program.norms) == 3
        assert len(program.rules) == 1
        assert len(program.checks) == 1
        assert len(program.yields) == 1
        assert len(program.rounds) == 1

    def test_cli_add_only_does_not_touch_flour(self, tmp_path, capsys):
        out = tmp_path / "book.den"
        out.write_text(BASE_DEN, encoding="utf-8")
        path = self._csv(
            tmp_path, "Наименование;Цена;Ед\nFlour;99,00;кг\nSalt;15,00;кг\n"
        )
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--add-only",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert "Режим: add-only" in captured.out
        assert "Обновлено price: 0" in captured.out
        assert "Добавлено price: 1" in captured.out
        assert "Без изменений: 1" in captured.out
        text = out.read_text(encoding="utf-8")
        assert "price flour 45,90 per kg from market3" in text
        assert "price flour 99,00" not in text
        assert "price salt" in text
        program = parse(text)
        flour = next(p for p in program.prices if p.item == "flour")
        assert flour.money == Money(4590)

    def test_cli_dry_run_does_not_modify_existing_file(self, tmp_path, capsys):
        out = tmp_path / "book.den"
        out.write_text(BASE_DEN, encoding="utf-8")
        before = out.read_bytes()
        path = self._csv(
            tmp_path, "Наименование;Цена;Ед\nFlour;52,00;кг\nSalt;15,00;кг\n"
        )
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--dry-run",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert out.read_bytes() == before
        assert "Режим: dry-run (файл не изменён)" in captured.out
        assert f"Будет обновлён: {out}" in captured.out
        assert "Добавлено price: 1" in captured.out
        assert "Обновлено price: 1" in captured.out
        assert "flour: 45,90 per kg → 52,00 per kg" in captured.out

    def test_cli_dry_run_new_draft_not_created(self, tmp_path, capsys):
        path = self._csv(tmp_path, "Товар;Цена;Ед\nМолоко;90,00;л\n")
        out = tmp_path / "new.den"
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--dry-run",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert not out.exists()
        assert "Режим: dry-run (файл не изменён)" in captured.out
        assert f"Будет создан: {out}" in captured.out
        assert "Добавлено price: 1" in captured.out

    @pytest.mark.parametrize(
        "flags",
        [
            ("--merge", "--add-only"),
            ("--merge", "--dry-run"),
            ("--add-only", "--dry-run"),
        ],
    )
    def test_cli_conflicting_modes_exit_1(self, tmp_path, capsys, flags):
        path = self._csv(tmp_path, "Товар;Цена;Ед\nМолоко;90,00;л\n")
        out = tmp_path / "x.den"
        code = main(
            [str(path), "--source", "market3", "--out", str(out), *flags]
        )
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert "взаимоисключающие" in captured.err
        for flag in flags:
            assert flag in captured.err
        assert not out.exists()

    def test_cli_fatal_errors_exit_1(self, tmp_path, capsys):
        out = tmp_path / "draft.den"
        code = main(
            [str(tmp_path / "nope.csv"), "--source", "market3", "--out", str(out)]
        )
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert captured.err.startswith("Ошибка: ")
        assert not out.exists()

        path = self._csv(tmp_path, "Товар;Цена;Ед\nХлеб;30,00;кг\n")
        code = main([str(path), "--source", "bad-id", "--out", str(out)])
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert "идентификатор source" in captured.err
        assert not out.exists()

        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--date",
                "2026-99-99",
            ]
        )
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert "некорректная дата" in captured.err
        assert not out.exists()

    def test_cli_broken_existing_out_left_untouched(self, tmp_path, capsys):
        out = tmp_path / "broken.den"
        broken = 'source s "S"\nprice a 1,00 from s\n'
        out.write_text(broken, encoding="utf-8")
        path = self._csv(tmp_path, "Товар;Цена;Ед\nХлеб;30,00;кг\n")
        code = main([str(path), "--source", "s", "--out", str(out)])
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert "не разбирается" in captured.err
        assert out.read_text(encoding="utf-8") == broken

    def test_cli_xlsx_creates_draft_round_trip(self, tmp_path, capsys):
        path = tmp_path / "price.xlsx"
        xlsx_file(
            path,
            [
                ["Наименование", "Цена", "Ед"],
                ["Говядина (кг)", "520,00", "кг"],
                ["Молоко", 90, "л"],
            ],
        )
        out = tmp_path / "market3.den"
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--date",
                "2026-12-19",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert "Импортировано: 2 из 2" in captured.out
        assert f"Создан черновик: {out}" in captured.out
        program = parse(out.read_text(encoding="utf-8"))
        assert len(program.prices) == 2
        by_item = {p.item: p for p in program.prices}
        assert by_item["govyadina_kg"].money == Money(52000)
        assert by_item["moloko"].unit is Unit.L
        assert program.sources_by_id["market3"].title == "Прайс из price.xlsx"

    def test_cli_merge_applies_alias_from_out(self, tmp_path, capsys):
        out = tmp_path / "book.den"
        out.write_text(ALIAS_DEN, encoding="utf-8")
        path = self._csv(tmp_path, "Наименование;Цена;Ед\nМука в/с;60,00;кг\n")
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--merge",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert "Добавлено price: 0" in captured.out
        assert "Обновлено price: 1" in captured.out
        assert "flour: 45,90 per kg → 60,00 per kg" in captured.out
        assert "новый item" not in captured.out
        text = out.read_text(encoding="utf-8")
        assert "price flour 60,00 per kg from market3" in text
        assert "muka_v_s" not in text
        assert text.count("alias ") == 2
        program = parse(text)
        assert program.aliases_by_original["Мука в/с"] == "flour"
        flour = next(p for p in program.prices if p.item == "flour")
        assert flour.money == Money(6000)

    def test_cli_merge_without_alias_warns_new_item(self, tmp_path, capsys):
        out = tmp_path / "book.den"
        out.write_text(BASE_DEN, encoding="utf-8")
        path = self._csv(tmp_path, "Наименование;Цена;Ед\nМука в/с;60,00;кг\n")
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--merge",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert (
            'Внимание: новый item: muka_v_s (оригинал: "Мука в/с"), '
            "проверьте, не дубль ли" in captured.out
        )
        assert "Добавлено price: 1" in captured.out
        assert "Обновлено price: 0" in captured.out
        text = out.read_text(encoding="utf-8")
        assert "price muka_v_s" in text
        assert "price flour 45,90 per kg from market3" in text

    def test_cli_dry_run_shows_new_item_warning(self, tmp_path, capsys):
        out = tmp_path / "book.den"
        out.write_text(BASE_DEN, encoding="utf-8")
        before = out.read_bytes()
        path = self._csv(tmp_path, "Наименование;Цена;Ед\nМука в/с;60,00;кг\n")
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--dry-run",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert out.read_bytes() == before
        assert "Режим: dry-run (файл не изменён)" in captured.out
        assert (
            'новый item: muka_v_s (оригинал: "Мука в/с"), проверьте, не дубль ли'
            in captured.out
        )
        assert "Добавлено price: 1" in captured.out











class TestPdfImport:
    """Шаг 10: импорт прайсов из PDF с текстовым слоем (без OCR)."""

    TABLE_ROWS = [
        ["Наименование", "Цена", "Ед"],
        ["Говядина", "520,00", "кг"],
        ["Молоко", "90,50", "л"],
        ["Специи", "12,50", "г"],
    ]

    def test_pdf_with_table_imports(self, tmp_path):
        path = pdf_table_file(tmp_path / "price.pdf", self.TABLE_ROWS)
        result = import_pdf(path, source_id="market4", skip_rows=1)
        assert result.total_rows == 3
        assert result.skipped_count == 0
        assert [(p.item_slug, p.price, p.unit, p.row_no) for p in result.prices] == [
            ("govyadina", Money(52000), Unit.KG, 2),
            ("moloko", Money(9050), Unit.L, 3),
            ("spetsii", Money(1_250_000), Unit.KG, 4),
        ]
        assert result.prices[0].item_original == "Говядина"
        assert result.prices[0].raw_unit == "кг"

    def test_pdf_without_grid_uses_text_heuristic(self, tmp_path):
        # Без линий-сетки extract_tables() пуст: строки режутся text-эвристикой
        # ("Говядина 520,00 кг" -> наименование целиком + цена + единица).
        path = pdf_table_file(
            tmp_path / "price.pdf", self.TABLE_ROWS, grid=False, title=""
        )
        result = import_pdf(path, source_id="market4", skip_rows=1)
        assert result.skipped_count == 0
        assert [(p.item_slug, p.price, p.unit, p.row_no) for p in result.prices] == [
            ("govyadina", Money(52000), Unit.KG, 2),
            ("moloko", Money(9050), Unit.L, 3),
            ("spetsii", Money(1_250_000), Unit.KG, 4),
        ]
        assert [p.item_original for p in result.prices] == [
            "Говядина",
            "Молоко",
            "Специи",
        ]

    def test_pdf_scan_returns_skipped_without_prices(self, tmp_path):
        path = pdf_canvas_file(tmp_path / "scan.pdf", [None])
        result = import_pdf(path, source_id="market4", skip_rows=1)
        assert result.prices == []
        assert result.imported_count == 0
        assert result.skipped == [importers.SkippedRow(1, PDF_NO_TEXT_REASON, ())]
        assert result.total_rows == 1
        assert result.total_rows == result.imported_count + result.skipped_count

    def test_pdf_mixed_pages_scans_skipped_text_imported(self, tmp_path):
        # Страница 1 — текст (>= 50 символов), страница 2 — скан (5 символов).
        path = pdf_canvas_file(
            tmp_path / "mixed.pdf",
            [
                [
                    "Наименование Цена Ед",
                    "Мука пшеничная в/с 60,00 кг",
                    "Соль поваренная 18,00 кг",
                ],
                ["Прайс"],
            ],
        )
        result = import_pdf(path, source_id="market4", skip_rows=1)
        assert [(p.item_slug, p.price, p.unit, p.row_no) for p in result.prices] == [
            ("muka_pshenichnaya_v_s", Money(6000), Unit.KG, 2),
            ("sol_povarennaya", Money(1800), Unit.KG, 3),
        ]
        assert result.skipped == [importers.SkippedRow(2, PDF_NO_TEXT_REASON, ())]
        assert result.total_rows == 3
        assert result.total_rows == result.imported_count + result.skipped_count

    def test_pdf_skips_bad_rows_with_reasons(self, tmp_path):
        path = pdf_table_file(
            tmp_path / "price.pdf",
            [
                ["Наименование", "Цена", "Ед"],
                ["Сахар", "80,00", "упак"],
                ["Молоко", "90,00", "л"],
            ],
        )
        result = import_pdf(path, source_id="market4", skip_rows=1)
        assert result.imported_count == 1
        assert result.skipped == [
            importers.SkippedRow(
                2, "неизвестная единица: упак", ("Сахар", "80,00", "упак")
            )
        ]

    def test_pdf_explicit_columns_override_order(self, tmp_path):
        path = pdf_table_file(
            tmp_path / "price.pdf",
            [
                ["Ед", "Цена", "Наименование"],
                ["кг", "80,00", "Сахар"],
                ["л", "90,50", "Молоко"],
            ],
        )
        result = import_pdf(
            path,
            source_id="market4",
            item_col=3,
            price_col=2,
            unit_col=1,
            skip_rows=1,
        )
        assert [(p.item_slug, p.unit, p.price) for p in result.prices] == [
            ("sakhar", Unit.KG, Money(8000)),
            ("moloko", Unit.L, Money(9050)),
        ]


    def test_pdf_aliases_applied(self, tmp_path):
        path = pdf_table_file(
            tmp_path / "price.pdf",
            [
                ["Наименование", "Цена", "Ед"],
                ["Мука в/с", "60,00", "кг"],
                ["Соль", "18,00", "кг"],
            ],
        )
        result = import_pdf(
            path,
            source_id="market4",
            skip_rows=1,
            aliases={"Мука в/с": "flour", "Соль": "salt"},
        )
        assert [(p.item_slug, p.via_alias) for p in result.prices] == [
            ("flour", True),
            ("salt", True),
        ]
        assert result.prices[0].item_original == "Мука в/с"
        assert result.prices[0].price == Money(6000)

    def test_pdf_draft_round_trip_parses(self, tmp_path):
        path = pdf_table_file(
            tmp_path / "price.pdf",
            [
                ["Наименование", "Цена", "Ед"],
                ["Говядина (кг)", "520,00", "кг"],
                ["Молоко", "90,50", "л"],
            ],
        )
        result = import_pdf(path, source_id="market4", skip_rows=1)
        update = new_draft_update(
            result,
            source_id="market4",
            source_name="Прайс из price.pdf",
            date="2026-12-19",
            source_file="price.pdf",
        )
        assert "price govyadina_kg" in update.text
        program = parse(update.text)
        assert [p.item for p in program.prices] == ["govyadina_kg", "moloko"]
        assert program.prices[0].money == Money(52000)
        assert program.sources_by_id["market4"].title == "Прайс из price.pdf"

    def test_pdf_missing_pdfplumber(self, tmp_path, monkeypatch):
        path = tmp_path / "price.pdf"
        path.write_bytes(b"%PDF-1.4\n")
        monkeypatch.setattr(importers, "pdfplumber", None)
        with pytest.raises(DenarImportError) as excinfo:
            import_pdf(path, source_id="market4")
        message = str(excinfo.value)
        assert "pdfplumber" in message
        assert "pip install pdfplumber" in message

    def test_pdf_wrong_extension_and_missing_file(self, tmp_path):
        csv_path = csv_file(tmp_path, "price.csv", "Товар;Цена;Ед\nХлеб;30,00;кг\n")
        with pytest.raises(DenarImportError) as excinfo:
            import_pdf(csv_path, source_id="market4")
        assert ".pdf" in str(excinfo.value)
        with pytest.raises(DenarImportError) as excinfo:
            import_pdf(tmp_path / "nope.pdf", source_id="market4")
        assert "не найден" in str(excinfo.value)


class TestPdfCli:
    """Шаг 10: CLI для .pdf — черновик, скан, merge/add-only/dry-run, alias."""

    HEADER = ["Наименование", "Цена", "Ед"]

    def _pdf(self, tmp_path, rows, name="price.pdf"):
        return pdf_table_file(tmp_path / name, [self.HEADER, *rows])

    def test_cli_pdf_creates_draft_exit_0(self, tmp_path, capsys):
        path = self._pdf(
            tmp_path, [["Говядина (кг)", "520,00", "кг"], ["Молоко", "90,50", "л"]]
        )
        out = tmp_path / "market4.den"
        code = main(
            [
                str(path),
                "--source",
                "market4",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--date",
                "2026-12-19",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert captured.err == ""
        assert out.exists()
        assert "Импортировано: 2 из 2" in captured.out
        assert f"Создан черновик: {out}" in captured.out
        assert "Добавлено price: 2" in captured.out
        program = parse(out.read_text(encoding="utf-8"))
        assert [p.item for p in program.prices] == ["govyadina_kg", "moloko"]
        assert program.sources_by_id["market4"].title == "Прайс из price.pdf"

    def test_cli_pdf_scan_exit_2_no_draft(self, tmp_path, capsys):
        path = pdf_canvas_file(tmp_path / "scan.pdf", [None])
        out = tmp_path / "market4.den"
        code = main([str(path), "--source", "market4", "--out", str(out)])
        captured = capsys.readouterr()
        assert code == 2
        assert captured.out == "PDF без текстового слоя, нужен OCR (повторите с --ocr)\n"
        assert captured.err == ""
        assert not out.exists()
        # то же и в --dry-run: файл не создаётся
        code = main(
            [str(path), "--source", "market4", "--out", str(out), "--dry-run"]
        )
        captured = capsys.readouterr()
        assert code == 2
        assert captured.out == "PDF без текстового слоя, нужен OCR (повторите с --ocr)\n"
        assert not out.exists()

    def test_cli_pdf_scan_keeps_existing_out_untouched(self, tmp_path, capsys):
        out = tmp_path / "book.den"
        out.write_text(BASE_DEN, encoding="utf-8")
        before = out.read_bytes()
        path = pdf_canvas_file(tmp_path / "scan.pdf", [None])
        code = main([str(path), "--source", "market3", "--out", str(out), "--merge"])
        captured = capsys.readouterr()
        assert code == 2
        assert captured.out == "PDF без текстового слоя, нужен OCR (повторите с --ocr)\n"
        assert out.read_bytes() == before

    def test_cli_pdf_merge_updates_flour_and_adds_salt(self, tmp_path, capsys):
        out = tmp_path / "book.den"
        out.write_text(BASE_DEN, encoding="utf-8")
        path = self._pdf(
            tmp_path, [["Flour", "52,00", "кг"], ["Salt", "15,00", "кг"]]
        )
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--date",
                "2026-01-02",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert "Режим: merge" in captured.out
        assert "Добавлено price: 1" in captured.out
        assert "Обновлено price: 1" in captured.out
        assert "flour: 45,90 per kg → 52,00 per kg" in captured.out
        text = out.read_text(encoding="utf-8")
        assert "price flour 52,00 per kg from market3" in text
        assert "price sugar 80,00 per kg from market3" in text
        assert "norm borsch flour 0,02 kg per portion" in text
        assert len(parse(text).prices) == 4

    def test_cli_pdf_add_only_does_not_touch_flour(self, tmp_path, capsys):
        out = tmp_path / "book.den"
        out.write_text(BASE_DEN, encoding="utf-8")
        path = self._pdf(
            tmp_path, [["Flour", "99,00", "кг"], ["Salt", "15,00", "кг"]]
        )
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--add-only",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert "Режим: add-only" in captured.out
        assert "Обновлено price: 0" in captured.out
        assert "Добавлено price: 1" in captured.out
        assert "Без изменений: 1" in captured.out
        text = out.read_text(encoding="utf-8")
        assert "price flour 45,90 per kg from market3" in text
        assert "price flour 99,00" not in text
        assert "price salt" in text

    def test_cli_pdf_dry_run_does_not_modify_existing_file(self, tmp_path, capsys):
        out = tmp_path / "book.den"
        out.write_text(BASE_DEN, encoding="utf-8")
        before = out.read_bytes()
        path = self._pdf(
            tmp_path, [["Flour", "52,00", "кг"], ["Salt", "15,00", "кг"]]
        )
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--dry-run",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert out.read_bytes() == before
        assert "Режим: dry-run (файл не изменён)" in captured.out
        assert "Добавлено price: 1" in captured.out
        assert "Обновлено price: 1" in captured.out

    def test_cli_pdf_dry_run_new_draft_not_created(self, tmp_path, capsys):
        path = self._pdf(tmp_path, [["Молоко", "90,00", "л"]])
        out = tmp_path / "new.den"
        code = main(
            [
                str(path),
                "--source",
                "market4",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--dry-run",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert not out.exists()
        assert "Режим: dry-run (файл не изменён)" in captured.out
        assert f"Будет создан: {out}" in captured.out

    def test_cli_pdf_merge_applies_alias_from_out(self, tmp_path, capsys):
        out = tmp_path / "book.den"
        out.write_text(ALIAS_DEN, encoding="utf-8")
        path = self._pdf(
            tmp_path, [["Мука в/с", "60,00", "кг"], ["Соль", "18,00", "кг"]]
        )
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--merge",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert "Добавлено price: 1" in captured.out
        assert "Обновлено price: 1" in captured.out
        assert "flour: 45,90 per kg → 60,00 per kg" in captured.out
        assert "новый item" not in captured.out
        text = out.read_text(encoding="utf-8")
        assert "price flour 60,00 per kg from market3" in text
        assert "price salt" in text
        assert "muka_v_s" not in text
        assert text.count("alias ") == 2
        program = parse(text)
        assert program.aliases_by_original == {"Мука в/с": "flour", "Соль": "salt"}
        by_item = {p.item: p for p in program.prices}
        assert by_item["flour"].money == Money(6000)
        assert by_item["salt"].money == Money(1800)


class TestOcrRows:
    """Шаг 11: сборка строк таблицы из слов OCR с координатами (ocr_rows)."""

    def test_words_grouped_into_rows_and_cells(self):
        assert importers.ocr_rows(OCR_FAKE_WORDS) == [
            ["Наименование", "Цена", "Ед"],
            ["Мука в/с", "60,00", "КГ"],
            ["Соль", "18,00", "КГ"],
        ]

    def test_word_order_in_input_does_not_matter(self):
        shuffled = list(reversed(OCR_FAKE_WORDS))
        assert importers.ocr_rows(shuffled) == importers.ocr_rows(OCR_FAKE_WORDS)

    def test_empty_noise_and_low_confidence_words_dropped(self):
        words = [
            importers.OcrWord("", 0, 10, 50, 50, 99.0),
            importers.OcrWord("   ", 0, 10, 50, 50, 99.0),
            importers.OcrWord("|", 10, 10, 12, 60, 99.0),
            importers.OcrWord("Мука", 100, 10, 200, 50, 90.0),
            importers.OcrWord(
                "шум", 220, 12, 300, 50, importers.OCR_MIN_CONFIDENCE - 1
            ),
        ]
        assert importers.ocr_rows(words) == [["Мука"]]

    def test_no_usable_words_returns_empty(self):
        assert importers.ocr_rows([]) == []
        assert importers.ocr_rows([importers.OcrWord("|", 0, 0, 10, 40, 95.0)]) == []

    def test_small_gap_glues_words_big_gap_splits_cell(self):
        words = [
            importers.OcrWord("Мука", 100, 100, 180, 140),
            importers.OcrWord("в/с", 190, 100, 240, 140),
            importers.OcrWord("60,00", 400, 100, 500, 140),
        ]
        assert importers.ocr_rows(words) == [["Мука в/с", "60,00"]]

    def test_neighbouring_lines_stay_separate(self):
        words = [
            importers.OcrWord("Мука", 100, 100, 180, 140),
            importers.OcrWord("60,00", 400, 100, 500, 140),
            importers.OcrWord("Соль", 100, 160, 180, 200),
            importers.OcrWord("18,00", 400, 160, 500, 200),
        ]
        assert importers.ocr_rows(words) == [["Мука", "60,00"], ["Соль", "18,00"]]


class TestOcrImport:
    """Шаг 11: import_pdf(..., ocr=True) — OCR страниц-сканов (движок-заглушка)."""

    HEADER = [["Наименование", "Цена", "Ед"]]

    def _scan(self, tmp_path, rows=None, name="scan.pdf"):
        return pdf_scan_file(tmp_path / name, rows or self.HEADER, dpi=100)

    def test_ocr_engine_imports_scan_rows(self, tmp_path):
        path = self._scan(tmp_path)
        result = import_pdf(
            path,
            source_id="market5",
            skip_rows=1,
            ocr=True,
            ocr_dpi=100,
            ocr_engine=fake_ocr_engine(OCR_FAKE_WORDS),
        )
        assert result.skipped == []
        assert [(p.item_slug, p.price, p.unit, p.row_no) for p in result.prices] == [
            ("muka_v_s", Money(6000), Unit.KG, 2),
            ("sol", Money(1800), Unit.KG, 3),
        ]
        assert result.prices[0].item_original == "Мука в/с"
        assert result.prices[0].raw_unit == "КГ"
        assert result.total_rows == 2
        assert result.total_rows == result.imported_count + result.skipped_count

    def test_scan_without_ocr_keeps_no_text_reason(self, tmp_path):
        path = self._scan(tmp_path)
        result = import_pdf(path, source_id="market5", skip_rows=1)
        assert result.prices == []
        assert result.skipped == [importers.SkippedRow(1, PDF_NO_TEXT_REASON, ())]
        assert result.total_rows == 1

    def test_ocr_engine_without_words_skips_page(self, tmp_path):
        path = self._scan(tmp_path)
        result = import_pdf(
            path,
            source_id="market5",
            skip_rows=1,
            ocr=True,
            ocr_dpi=100,
            ocr_engine=fake_ocr_engine([]),
        )
        assert result.prices == []
        assert result.skipped == [importers.SkippedRow(1, PDF_OCR_EMPTY_REASON, ())]
        assert result.total_rows == 1
        assert result.total_rows == result.imported_count + result.skipped_count

    def test_ocr_engine_used_only_for_scan_pages(self, tmp_path):
        # Страница 1 — текст (>= 50 символов), страница 2 — скан без текста.
        path = pdf_canvas_file(
            tmp_path / "mixed.pdf",
            [
                [
                    "Наименование Цена Ед",
                    "Мука пшеничная в/с 60,00 кг",
                    "Соль поваренная 18,00 кг",
                ],
                None,
            ],
        )
        calls = []
        result = import_pdf(
            path,
            source_id="market5",
            skip_rows=1,
            ocr=True,
            ocr_dpi=100,
            ocr_engine=fake_ocr_engine(OCR_ITEM_WORDS, calls),
        )
        assert len(calls) == 1  # OCR вызывался только для страницы-скана
        assert [(p.item_slug, p.row_no) for p in result.prices] == [
            ("muka_pshenichnaya_v_s", 2),
            ("sol_povarennaya", 3),
            ("muka_v_s", 4),
            ("sol", 5),
        ]
        assert result.skipped == []
        assert result.total_rows == 4

    def test_ocr_aliases_applied(self, tmp_path):
        path = self._scan(tmp_path)
        result = import_pdf(
            path,
            source_id="market5",
            skip_rows=1,
            ocr=True,
            ocr_dpi=100,
            ocr_engine=fake_ocr_engine(OCR_FAKE_WORDS),
            aliases={"Мука в/с": "flour", "Соль": "salt"},
        )
        assert [
            (p.item_slug, p.via_alias, p.item_original) for p in result.prices
        ] == [
            ("flour", True, "Мука в/с"),
            ("salt", True, "Соль"),
        ]

    def test_ocr_respects_explicit_columns(self, tmp_path):
        words = (
            importers.OcrWord("кг", 100, 100, 140, 140, 95.0),
            importers.OcrWord("60,00", 400, 100, 500, 140, 95.0),
            importers.OcrWord("Мука в/с", 700, 100, 900, 140, 95.0),
        )
        path = self._scan(tmp_path, [["Ед", "Цена", "Наименование"]])
        result = import_pdf(
            path,
            source_id="market5",
            item_col=3,
            price_col=2,
            unit_col=1,
            ocr=True,
            ocr_dpi=100,
            ocr_engine=fake_ocr_engine(words),
        )
        assert [(p.item_slug, p.unit, p.price) for p in result.prices] == [
            ("muka_v_s", Unit.KG, Money(6000)),
        ]

    def test_ocr_missing_tesserocr_raises_hint(self, tmp_path, monkeypatch):
        path = self._scan(tmp_path)
        monkeypatch.setattr(importers, "tesserocr", None)
        with pytest.raises(DenarImportError) as excinfo:
            import_pdf(path, source_id="market5", ocr=True)
        message = str(excinfo.value)
        assert "tesserocr" in message
        assert "pip install tesserocr" in message

    def test_ocr_missing_pypdfium2_raises_hint(self, tmp_path, monkeypatch):
        path = self._scan(tmp_path)
        monkeypatch.setattr(importers, "pdfium", None)
        with pytest.raises(DenarImportError) as excinfo:
            import_pdf(
                path,
                source_id="market5",
                ocr=True,
                ocr_engine=fake_ocr_engine(OCR_FAKE_WORDS),
            )
        message = str(excinfo.value)
        assert "pypdfium2" in message
        assert "pip install pypdfium2" in message

    def test_ocr_missing_tessdata_raises_hint(self, tmp_path, monkeypatch):
        path = self._scan(tmp_path)
        monkeypatch.setattr(importers, "tesserocr", object())
        monkeypatch.setattr(importers, "ocr_tessdata_dir", lambda: None)
        with pytest.raises(DenarImportError) as excinfo:
            import_pdf(path, source_id="market5", ocr=True)
        message = str(excinfo.value)
        assert "traineddata" in message
        assert "DENAR_TESSDATA" in message

    @pytest.mark.parametrize("bad_dpi", [0, 71, 601, True, "300"])
    def test_ocr_dpi_validated(self, tmp_path, bad_dpi):
        path = self._scan(tmp_path)
        with pytest.raises(DenarImportError) as excinfo:
            import_pdf(
                path,
                source_id="market5",
                ocr=True,
                ocr_dpi=bad_dpi,
                ocr_engine=fake_ocr_engine(OCR_FAKE_WORDS),
            )
        assert "ocr_dpi" in str(excinfo.value)

    def test_ocr_off_does_not_require_ocr_modules(self, tmp_path, monkeypatch):
        # Без ocr=True импорт скана не требует tesserocr/pypdfium2.
        path = self._scan(tmp_path)
        monkeypatch.setattr(importers, "tesserocr", None)
        monkeypatch.setattr(importers, "pdfium", None)
        result = import_pdf(path, source_id="market5", skip_rows=1)
        assert result.skipped == [importers.SkippedRow(1, PDF_NO_TEXT_REASON, ())]

    def test_ocr_engine_error_wrapped(self, tmp_path):
        path = self._scan(tmp_path)

        def broken_engine(image):
            raise RuntimeError("движок сломался")

        with pytest.raises(DenarImportError) as excinfo:
            import_pdf(
                path,
                source_id="market5",
                ocr=True,
                ocr_dpi=100,
                ocr_engine=broken_engine,
            )
        message = str(excinfo.value)
        assert "движок сломался" in message
        assert "страницу 1" in message


class TestOcrAvailability:
    """Шаг 11: ocr_available, ocr_tessdata_dir, resolve_ocr_lang, render_pdf_page."""

    def test_ocr_available_false_without_tesserocr(self, monkeypatch):
        monkeypatch.setattr(importers, "tesserocr", None)
        assert importers.ocr_available() is False

    def test_ocr_available_false_without_pypdfium2(self, monkeypatch):
        monkeypatch.setattr(importers, "pdfium", None)
        assert importers.ocr_available() is False

    def test_ocr_available_false_without_tessdata(self, monkeypatch):
        monkeypatch.setattr(importers, "ocr_tessdata_dir", lambda: None)
        assert importers.ocr_available() is False

    def test_ocr_available_returns_bool(self):
        assert isinstance(importers.ocr_available(), bool)

    def test_tessdata_dir_from_denar_tessdata_env(self, tmp_path, monkeypatch):
        (tmp_path / "rus.traineddata").write_bytes(b"stub")
        monkeypatch.setenv("DENAR_TESSDATA", str(tmp_path))
        monkeypatch.delenv("TESSDATA_PREFIX", raising=False)
        assert importers.ocr_tessdata_dir() == tmp_path

    def test_tessdata_dir_from_tessdata_prefix_env(self, tmp_path, monkeypatch):
        (tmp_path / "eng.traineddata").write_bytes(b"stub")
        monkeypatch.delenv("DENAR_TESSDATA", raising=False)
        monkeypatch.setenv("TESSDATA_PREFIX", str(tmp_path))
        assert importers.ocr_tessdata_dir() == tmp_path

    def _isolate_tessdata(self, tmp_path, monkeypatch):
        """Убирает «штатные» каталоги данных, чтобы проверять только env."""
        monkeypatch.setattr(importers, "tesserocr", None)
        monkeypatch.setattr(importers.sys, "prefix", str(tmp_path / "prefix"))
        monkeypatch.delenv("TESSDATA_PREFIX", raising=False)

    def test_tessdata_dir_skips_empty_env_dir(self, tmp_path, monkeypatch):
        empty = tmp_path / "empty"
        empty.mkdir()
        self._isolate_tessdata(tmp_path, monkeypatch)
        monkeypatch.setenv("DENAR_TESSDATA", str(empty))
        assert importers.ocr_tessdata_dir() is None

    def test_tessdata_dir_skips_missing_env_dir(self, tmp_path, monkeypatch):
        self._isolate_tessdata(tmp_path, monkeypatch)
        monkeypatch.setenv("DENAR_TESSDATA", str(tmp_path / "nope"))
        assert importers.ocr_tessdata_dir() is None

    def test_resolve_ocr_lang_default_all_installed(self, tmp_path):
        for name in ("rus", "eng"):
            (tmp_path / f"{name}.traineddata").write_bytes(b"stub")
        assert importers.resolve_ocr_lang(None, tmp_path) == "rus+eng"

    def test_resolve_ocr_lang_default_single(self, tmp_path):
        (tmp_path / "rus.traineddata").write_bytes(b"stub")
        assert importers.resolve_ocr_lang(None, tmp_path) == "rus"

    def test_resolve_ocr_lang_explicit(self, tmp_path):
        for name in ("rus", "eng"):
            (tmp_path / f"{name}.traineddata").write_bytes(b"stub")
        assert importers.resolve_ocr_lang("eng+rus", tmp_path) == "eng+rus"

    def test_resolve_ocr_lang_missing_language(self, tmp_path):
        (tmp_path / "rus.traineddata").write_bytes(b"stub")
        with pytest.raises(DenarImportError) as excinfo:
            importers.resolve_ocr_lang("rus+deu", tmp_path)
        assert "deu.traineddata" in str(excinfo.value)

    def test_resolve_ocr_lang_no_rus_or_eng(self, tmp_path):
        (tmp_path / "osd.traineddata").write_bytes(b"stub")
        with pytest.raises(DenarImportError) as excinfo:
            importers.resolve_ocr_lang(None, tmp_path)
        assert "rus.traineddata" in str(excinfo.value)

    def test_render_pdf_page_grayscale_a4(self, tmp_path):
        pytest.importorskip("pypdfium2")
        path = pdf_table_file(
            tmp_path / "price.pdf", [["Наименование", "Цена", "Ед"]]
        )
        image = importers.render_pdf_page(path, 1, dpi=72)
        assert image.mode == "L"
        # A4 = 595x842 pt; при 72 dpi 1 pt = 1 px.
        assert abs(image.width - 595) <= 2
        assert abs(image.height - 842) <= 2
        with pytest.raises(DenarImportError) as excinfo:
            importers.render_pdf_page(path, 2, dpi=72)
        assert "страница 2" in str(excinfo.value)

    def test_render_pdf_page_dpi_scales(self, tmp_path):
        pytest.importorskip("pypdfium2")
        path = pdf_table_file(
            tmp_path / "price.pdf", [["Наименование", "Цена", "Ед"]]
        )
        small = importers.render_pdf_page(path, 1, dpi=72)
        big = importers.render_pdf_page(path, 1, dpi=144)
        assert abs(big.width - 2 * small.width) <= 2


@requires_tesseract
class TestOcrTesseract:
    """Шаг 11: настоящий Tesseract (tesserocr) распознаёт скан прайса."""

    def test_real_ocr_imports_scan_rows(self, ocr_scan_pdf):
        result = import_pdf(ocr_scan_pdf, source_id="market5", skip_rows=1, ocr=True)
        assert result.skipped == []
        assert [
            (p.item_original, p.price, p.unit, p.row_no) for p in result.prices
        ] == [
            ("Мука в/с", Money(6000), Unit.KG, 2),
            ("Соль", Money(1800), Unit.KG, 3),
        ]
        assert result.total_rows == 2

    def test_real_ocr_image_words_to_rows(self, ocr_scan_pdf):
        image = importers.render_pdf_page(ocr_scan_pdf, 1)
        words = importers.ocr_image_words(image, lang="rus")
        assert words  # слова с рамками и уверенностью
        rows = [
            [cell.lower() for cell in row] for row in importers.ocr_rows(words)
        ]
        # OCR может менять регистр («КГ»/«кг»); цены и наименования узнаются.
        assert ["мука в/с", "60,00", "кг"] in rows
        assert ["соль", "18,00", "кг"] in rows

    def test_real_ocr_tessdata_without_languages_raises(self, ocr_scan_pdf, tmp_path):
        empty = tmp_path / "tessdata"
        empty.mkdir()
        image = importers.render_pdf_page(ocr_scan_pdf, 1, dpi=72)
        with pytest.raises(DenarImportError) as excinfo:
            importers.ocr_image_words(image, tessdata=empty)
        assert "traineddata" in str(excinfo.value)

    def test_real_ocr_unknown_lang_raises(self, ocr_scan_pdf):
        image = importers.render_pdf_page(ocr_scan_pdf, 1, dpi=72)
        with pytest.raises(DenarImportError) as excinfo:
            importers.ocr_image_words(image, lang="deu")
        assert "deu.traineddata" in str(excinfo.value)


class TestOcrCli:
    """Шаг 11: CLI --ocr / --ocr-lang (движок-заглушка, проверки аргументов)."""

    def _patch_engine(self, monkeypatch, words):
        """Подменяет import_prices.import_pdf: подставляет OCR-движок-заглушку."""
        import denar.import_prices as import_prices_module

        real_import_pdf = import_prices_module.import_pdf

        def wrapper(path, **kwargs):
            kwargs["ocr_engine"] = fake_ocr_engine(words)
            return real_import_pdf(path, **kwargs)

        monkeypatch.setattr(import_prices_module, "import_pdf", wrapper)

    def _scan(self, tmp_path):
        return pdf_scan_file(
            tmp_path / "scan.pdf", [["Наименование", "Цена", "Ед"]], dpi=100
        )

    def test_cli_ocr_scan_creates_draft(self, tmp_path, capsys, monkeypatch):
        path = self._scan(tmp_path)
        self._patch_engine(monkeypatch, OCR_FAKE_WORDS)
        out = tmp_path / "market5.den"
        code = main(
            [
                str(path),
                "--source",
                "market5",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--date",
                "2026-12-19",
                "--ocr",
                "--ocr-lang",
                "rus",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert captured.err == ""
        assert "Импортировано: 2 из 2" in captured.out
        assert f"Создан черновик: {out}" in captured.out
        program = parse(out.read_text(encoding="utf-8"))
        assert [p.item for p in program.prices] == ["muka_v_s", "sol"]
        assert program.prices[0].money == Money(6000)
        assert program.sources_by_id["market5"].title == "Прайс из scan.pdf"

    def test_cli_ocr_merge_keeps_manual_prices(self, tmp_path, capsys, monkeypatch):
        out = tmp_path / "book.den"
        out.write_text(BASE_DEN, encoding="utf-8")
        path = self._scan(tmp_path)
        self._patch_engine(monkeypatch, OCR_FAKE_WORDS)
        code = main(
            [
                str(path),
                "--source",
                "market3",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--ocr",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert "Добавлено price: 2" in captured.out
        assert "Обновлено price: 0" in captured.out
        assert (
            'новый item: muka_v_s (оригинал: "Мука в/с"), проверьте, не дубль ли'
            in captured.out
        )
        text = out.read_text(encoding="utf-8")
        assert "price muka_v_s" in text
        assert "price sol" in text
        assert "price flour 45,90 per kg from market3" in text
        assert "norm borsch flour 0,02 kg per portion" in text

    def test_cli_ocr_empty_engine_exit_2_message(self, tmp_path, capsys, monkeypatch):
        path = self._scan(tmp_path)
        self._patch_engine(monkeypatch, [])
        out = tmp_path / "market5.den"
        code = main([str(path), "--source", "market5", "--out", str(out), "--ocr"])
        captured = capsys.readouterr()
        assert code == 2
        assert captured.out == "PDF: OCR не распознал текст ни на одной странице\n"
        assert captured.err == ""
        assert not out.exists()

    def test_cli_ocr_empty_engine_keeps_existing_out(
        self, tmp_path, capsys, monkeypatch
    ):
        out = tmp_path / "book.den"
        out.write_text(BASE_DEN, encoding="utf-8")
        before = out.read_bytes()
        path = self._scan(tmp_path)
        self._patch_engine(monkeypatch, [])
        code = main(
            [str(path), "--source", "market3", "--out", str(out), "--merge", "--ocr"]
        )
        captured = capsys.readouterr()
        assert code == 2
        assert captured.out == "PDF: OCR не распознал текст ни на одной странице\n"
        assert out.read_bytes() == before

    def test_cli_ocr_lang_without_ocr_is_error(self, tmp_path, capsys):
        path = pdf_canvas_file(tmp_path / "scan.pdf", [None])
        out = tmp_path / "out.den"
        code = main(
            [str(path), "--source", "market4", "--out", str(out), "--ocr-lang", "rus"]
        )
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert "--ocr" in captured.err
        assert not out.exists()

    def test_cli_ocr_on_csv_is_error(self, tmp_path, capsys):
        path = csv_file(tmp_path, "price.csv", "Товар;Цена;Ед\nХлеб;30,00;кг\n")
        out = tmp_path / "out.den"
        code = main([str(path), "--source", "market4", "--out", str(out), "--ocr"])
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert "--ocr" in captured.err
        assert ".pdf" in captured.err
        assert not out.exists()

    def test_cli_ocr_unavailable_is_error_exit_1(self, tmp_path, capsys, monkeypatch):
        path = pdf_canvas_file(tmp_path / "scan.pdf", [None])
        out = tmp_path / "out.den"
        monkeypatch.setattr(importers, "tesserocr", None)
        code = main([str(path), "--source", "market4", "--out", str(out), "--ocr"])
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert "Ошибка:" in captured.err
        assert "tesserocr" in captured.err
        assert not out.exists()


@requires_tesseract
class TestOcrCliTesseract:
    """Шаг 11: CLI --ocr с настоящим Tesseract (интеграция)."""

    def test_cli_real_ocr_scan_creates_draft(self, tmp_path, capsys, ocr_scan_pdf):
        out = tmp_path / "market5.den"
        code = main(
            [
                str(ocr_scan_pdf),
                "--source",
                "market5",
                "--out",
                str(out),
                "--skip-rows",
                "1",
                "--date",
                "2026-12-19",
                "--ocr",
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert captured.err == ""
        assert "Импортировано: 2 из 2" in captured.out
        assert "Пропущено: 0" in captured.out
        program = parse(out.read_text(encoding="utf-8"))
        assert [(p.item, p.money) for p in program.prices] == [
            ("muka_v_s", Money(6000)),
            ("sol", Money(1800)),
        ]


