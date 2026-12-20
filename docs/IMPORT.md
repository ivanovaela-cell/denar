# Импорт прайсов: Excel, CSV, PDF и OCR

## Импорт прайсов (Excel/CSV/PDF)

Модуль `denar.importers` читает прайс-лист (`.csv`, `.xlsx`, `.pdf` с текстовым
слоем или PDF-скан с OCR) и превращает его в строки `price` черновика `.den`;
CLI `denar.import_prices` создаёт новый черновик или обновляет существующий
`.den`. Примеры прайсов — `examples/sample_price.xlsx`, `examples/sample_price.pdf`
(текстовый слой) и `examples/sample_scan.pdf` (скан того же прайса;
`Наименование | Цена | Ед`: `Мука в/с`, `Соль`):

```
denar import прайс.csv --source market3 --out examples/market3.den --skip-rows 1
denar import прайс.xlsx --source market3 --out examples/market3.den --skip-rows 1
denar import прайс.pdf --source market4 --out examples/market4.den --skip-rows 1
denar import examples/sample_scan.pdf --source market5 --out examples/market5.den --skip-rows 1 --ocr
denar import прайс.csv --source market3 --out examples/market3.den --skip-rows 1 --dry-run
denar import прайс.csv --source market3 --out examples/market3.den --skip-rows 1 --add-only
```

Аргументы CLI: `path` (файл `.csv`, `.xlsx` или `.pdf` — с текстовым слоем или
скан, тогда с `--ocr`), `--source <ID>` (id источника, обязателен), `--out
<file>` (файл `.den`: создаётся или обновляется), `--name "<название>"` (по
умолчанию `"Прайс из <файл>"`), `--date YYYY-MM-DD` (по умолчанию сегодня),
`--sheet "<лист>"` (лист `.xlsx`, по умолчанию активный; для `.pdf` не
используется),
`--item-col/--price-col/--unit-col <N>` (номера колонок, с 1), `--skip-rows N`
(пропустить первые N строк, например заголовок); режимы `--merge` /
`--add-only` / `--dry-run` взаимоисключающие (два флага сразу — ошибка CLI,
код 1); `--ocr` (PDF: распознавать страницы-сканы Tesseract-ом) и `--ocr-lang
LANG` (языки Tesseract, только вместе с `--ocr`).

### Форматы и колонки

* `.csv` — разделитель `;` или `,` определяется по первой строке; кодировки
  UTF-8, UTF-8 с BOM, cp1251. В CSV с запятой-разделителем дробные цены
  пишутся через точку (`520.00`) или в кавычках (`"520,00"`); надёжнее `;`.
* `.xlsx` — через `openpyxl` (см. `requirements.txt`); если `openpyxl` не
  установлен — `DenarImportError` с подсказкой по установке, CSV работает без
  него.
* `.pdf` — через `pdfplumber` (см. `requirements.txt`): текстовый слой, а для
  сканов — OCR (`--ocr`; `tesserocr` + данные Tesseract); если `pdfplumber` не
  установлен — `DenarImportError` с подсказкой. Подробности и ограничения — в
  разделах «Импорт PDF (текстовый слой)» и «Импорт PDF-сканов (OCR)».
* Колонки по умолчанию подбираются эвристикой: item — первая нечисловая;
  price — колонка со словом «цена»/«price» или с максимумом чисел с 2 знаками;
  unit — колонка, где чаще встречаются единицы. Если не вышло — ошибка с
  подсказкой задать колонки явно (`--item-col` и т. д.).

### Числа и единицы

Цены: `45,90`, `45.90`, `45.9`, `1 234,56`, `45,90 руб` (хвост после числа —
валюта/пояснение — отбрасывается; пробелы внутри числа — разряды тысяч).
Более 2 знаков после разделителя или цифры сразу после числа — строка
пропускается.

| В прайсе                             | В `.den` | Цена                          |
|--------------------------------------|----------|-------------------------------|
| `кг`, `кг.`, `килограмм`, `kg`       | `kg`     | как есть                      |
| `г`, `г.`, `гр`                      | `kg`     | × 1000 (за грамм → за кг)     |
| `л`, `л.`, `литр`, `l`               | `l`      | как есть                      |
| `мл`                                 | `l`      | × 1000 (за мл → за л)         |
| `шт`, `шт.`, `штука`, `штуки`, `pcs` | `pcs`    | как есть                      |

Регистр и точка по краям не важны (`Кг.` == `кг`). Неизвестная единица —
строка пропускается с причиной `неизвестная единица: <X>`. Алиасы живут только
в импортёре: сам язык `.den` по-прежнему знает лишь `kg`, `l`, `pcs`,
`portion`.

### Слаги и оригиналы

`item` в `.den` — идентификатор (буква/`_`, далее буквы/цифры/`_`). Импортёр
делает из названия ASCII-слаг: нижний регистр, кириллица транслитерируется
(`Мука в/с 1 кг` → `muka_v_s_1_kg`, `Специи` → `spetsii`), пунктуация → `_`
(повторы схлопываются), если слаг начинается с цифры — префикс `i_`; коллизии
разрешаются суффиксами `_2`, `_3`. В черновике рядом с каждой ценой в
комментарии остаётся оригинал и номер строки источника:

```
price govyadina_kg  520,00 per kg from market3   # "Говядина (кг)", строка 2
```

Шапка черновика содержит таблицу соответствий `slug <-> оригинал`. Если
наименование из прайса должно попасть в уже существующий `item` (а не стать
новым), задайте `alias` — см. следующий раздел.

### Словарь соответствий (alias)

`merge` обновляет существующий `price` только тогда, когда слаг строки прайса
совпал с `item` в `.den`. Русские наименования автослагом превращаются в
другой идентификатор (`Мука в/с` -> `muka_v_s`, а в `.den` — `flour`), и без
подсказки импорт добавит новый item вместо обновления. Словарь соответствий
задаётся в самом `.den` строками `alias`:

```
alias "Мука в/с" = flour
alias "Соль"    = salt
```

* синтаксис: `alias "<оригинал из прайса>" = <item>`; оригинал — строка в
  кавычках (сравнение точное, после обрезки пробелов по краям; регистр важен,
  «нечёткого» поиска нет), справа — идентификатор `item` как в `price`;
* `alias` — утверждение языка (AST: `Alias(original, slug, line)`), но на
  вычисления (`evaluate`, `report`) не влияет: это подсказка только для
  импорта; `item` он не объявляет и `source` не требует, место в файле
  произвольно;
* дубликат оригинала — ошибка разбора с номером строки (`Строка N: alias для
  'Мука в/с' уже объявлен в строке M`); разные оригиналы на один `item` — можно
  (`alias "Мука в/с" = flour` и `alias "Мука пшеничная" = flour`);
* при импорте в существующий `.den` (`--merge`, `--add-only`, `--dry-run`)
  строки `alias` читаются из `--out` и применяются к строкам прайса:
  `Мука в/с` получает slug `flour`, оригинал остаётся в комментарии
  (`# "Мука в/с", строка 2`), строка обновляет `price flour ... from <source>`
  на месте, а не добавляет новый item; если на один slug приходится два разных
  оригинала в прайсе, второй получает суффикс `_2`;
* строки `alias` в `--out` не дублируются и не изменяются;
* если строка прайса не попала в `alias` и её автослаг не совпал ни с одним
  существующим `item`, добавляется новый `price`, а в stdout печатается
  предупреждение `Внимание: новый item: muka_v_s (оригинал: "Мука в/с"),
  проверьте, не дубль ли` — повод дописать `alias` (видно и в `--dry-run`);
* новый черновик (`--out` ещё не существует) строится автослагами: alias взять
  неоткуда; допишите `alias` в `.den` и повторите импорт с `--merge`;
* Python API: `importers.import_table(..., aliases={"Мука в/с": "flour"})`,
  `importers.apply_aliases(result, aliases)`, `parser.Program.aliases` /
  `aliases_by_original`, признак `ImportedPrice.via_alias`.

Пример: в `.den` с `source market ...` и `price flour ... from market` добавьте
`alias "Мука в/с" = flour` и `alias "Соль" = salt`, затем импортируйте
`examples/sample_price.xlsx`:

```
denar import examples/sample_price.xlsx --source market --out book.den --skip-rows 1 --merge
```

```
Обновлено price: 2
  flour: 45,90 per kg → 60,00 per kg (строка 2)
  salt: 15,00 per kg → 18,00 per kg (строка 3)
```

Без `alias` та же команда добавит `price muka_v_s ...` и предупредит
`новый item: muka_v_s (оригинал: "Мука в/с"), проверьте, не дубль ли`.

### Импорт PDF (текстовый слой)

PDF-прайс **с текстовым слоем** (не скан) импортируется той же командой, что
`.csv`/`.xlsx`: формат определяется по расширению, все режимы и коды возврата
работают одинаково.

```
denar import examples/sample_price.pdf --source market4 --out examples/market4.den --skip-rows 1
denar import examples/sample_price.pdf --source market4 --out examples/market4.den --skip-rows 1 --merge
denar import examples/sample_price.pdf --source market4 --out examples/market4.den --skip-rows 1 --dry-run
denar import examples/sample_price.pdf --source market4 --out examples/market4.den --skip-rows 1 --add-only
```

* текст страницы: `page.extract_text()` должен вернуть не меньше 50 символов
  (после обрезки пробелов); страница короче считается сканом и пропускается с
  причиной `PDF без текстового слоя (нужен OCR)` — в сводке `Пропущено` её
  `row_no` равен номеру страницы (с 1);
* таблицы извлекаются `page.extract_tables()` (таблицы с линиями-сеткой); если
  на странице таблиц нет — text-эвристика по строкам текста: строка режется по
  двум и более пробелам, а если пробелы схлопнуты в один — наименование берётся
  целиком слева, справа последние два слова `<цена> <единица>` (`Мука в/с
  60,00 кг` → `["Мука в/с", "60,00", "кг"]`);
* дальше всё как для Excel/CSV: колонки по эвристике (`item` — первая
  нечисловая, `price` — «цена»/числа с 2 знаками, `unit` — кг/г/л/мл/шт) или
  `--item-col/--price-col/--unit-col`, `--skip-rows`, нормализация цен,
  единицы-алиасы (`г`/`мл` ×1000), слаги, `alias` из `--out` (обновляет
  существующий `price`, а не плодит дубли) и предупреждение «новый item»;
  `row_no` — сквозной номер извлечённой строки по документу (с 1);
* **сканы**: если текстового слоя нет ни на одной странице, а `--ocr` не задан,
  импорт ничего не пишет — stdout `PDF без текстового слоя, нужен OCR (повторите
  с --ocr)`, код возврата `2`, черновик не создаётся и существующий `--out` не
  меняется; как распознать скан — см. «Импорт PDF-сканов (OCR)»;
* смешанный PDF (текстовые страницы + сканы): текстовые страницы
  импортируются, сканы попадают в `Пропущено` (код `2`), `total_rows ==
  imported_count + skipped_count`;
* Python API: `importers.import_pdf(path, *, source_id, source_name=None,
  date=None, item_col=None, price_col=None, unit_col=None, skip_rows=0,
  aliases=None, ocr=False, ocr_lang=None, ocr_dpi=300, ocr_engine=None) ->
  ImportResult`; константы `importers.PDF_NO_TEXT_REASON`,
  `importers.PDF_MIN_TEXT_CHARS` (50), `importers.HAS_PDFPLUMBER`; параметры и
  функции OCR — в разделе «Импорт PDF-сканов (OCR)».

### Импорт PDF-сканов (OCR)

PDF-скан (страницы без текстового слоя: только картинка) распознаётся той же
командой с флагом `--ocr`:

```
denar import examples/sample_scan.pdf --source market5 --out examples/market5.den --skip-rows 1 --ocr
denar import examples/sample_scan.pdf --source market --out book.den --skip-rows 1 --merge --ocr
denar import examples/sample_scan.pdf --source market5 --out examples/market5.den --skip-rows 1 --ocr --dry-run
```

Как это работает:

* страница, где `page.extract_text()` вернул меньше 50 символов, считается
  сканом и при `--ocr` рендерится в картинку 300 DPI (`pypdfium2`; разрешение в
  Python API — `ocr_dpi`);
* картинка распознаётся Tesseract-ом (`tesserocr`): берутся слова с рамками и
  уверенностью; пустые слова, слова без букв/цифр (`|` — линии сетки на скане)
  и слова с уверенностью ниже 30 отбрасываются;
* слова собираются в строки таблицы: по вертикали в одну строку попадают слова
  с общим центром (в пределах половины высоты слова/строки); по горизонтали
  разрыв шире ~1,2 высоты слова начинает новую ячейку, меньший разрыв склеивает
  слова через пробел (`Мука` + `в/с` → `Мука в/с`); строки идут сверху вниз;
* дальше — общий конвейер CSV/XLSX/PDF: колонки по эвристике или
  `--item-col/--price-col/--unit-col`, `--skip-rows` (обычно `1` — шапка
  таблицы), цены, единицы-алиасы, слаги, `alias` из `--out`, режимы
  merge/add-only/dry-run. `row_no` строк — сквозной номер по документу (текст +
  OCR); `row_no` пропущенной страницы-скана — её номер;
* текстовые страницы PDF с `--ocr` читаются текстовым слоем (OCR для них не
  запускается); смешанный PDF (текст + сканы) импортируется целиком;
* если `--ocr` не распознал текст ни на одной странице: stdout `PDF: OCR не
  распознал текст ни на одной странице`, код `2`, файл не создаётся и не
  меняется; страница-скан без текста в смешанном PDF попадает в `Пропущено` с
  причиной `PDF: OCR не распознал текст на странице`;
* `--ocr` применим только к `.pdf` (на `.csv`/`.xlsx` — ошибка CLI, код 1);
  `--ocr-lang` без `--ocr` — тоже ошибка CLI (код 1).

Что нужно установить (один раз):

```
python -m pip install tesserocr pypdfium2
```

* `tesserocr` — Tesseract для Python (в wheel для Windows уже встроен
  Tesseract 5; см. `requirements.txt`), `pypdfium2` — рендер страниц PDF (обычно
  уже стоит вместе с `pdfplumber`);
* данные языков Tesseract — файлы `rus.traineddata` и `eng.traineddata` — в
  каталог `<окружение>/share/tessdata` (у `.venv` это
  `.venv/share/tessdata`), либо в каталог из переменной окружения
  `DENAR_TESSDATA` (или `TESSDATA_PREFIX`). Скачать:
  `rus.traineddata` — https://github.com/tesseract-ocr/tessdata_best/raw/main/rus.traineddata
  (точнее), `eng.traineddata` — https://github.com/tesseract-ocr/tessdata_fast/raw/main/eng.traineddata;
* языки по умолчанию — все установленные из `rus`/`eng` (`rus+eng`); свой набор
  задаётся `--ocr-lang` (например, `--ocr-lang rus`), каждый язык должен быть
  установлен;
* нет `tesserocr`/`pypdfium2`/данных Tesseract при `--ocr` — ошибка CLI (код 1,
  подсказка в stderr), файл не тронут; без `--ocr` эти пакеты не нужны.

Python API: `importers.import_pdf(..., ocr=True, ocr_lang=None, ocr_dpi=300,
ocr_engine=None)`, `importers.OcrWord`, `importers.ocr_image_words(image, *,
lang=None, tessdata=None)`, `importers.ocr_rows(words)`,
`importers.render_pdf_page(path, page_no, *, dpi=300)`,
`importers.ocr_available()`, `importers.ocr_tessdata_dir()`,
`importers.resolve_ocr_lang(lang, tessdata_dir)`; константы
`importers.OCR_DPI` (300), `importers.OCR_MIN_CONFIDENCE` (30.0),
`importers.OCR_COLUMN_GAP` (1.2), `importers.PDF_OCR_EMPTY_REASON`,
`importers.HAS_TESSEROCR`, `importers.HAS_PYPDFIUM2`. `ocr_engine` — свой движок
`(PIL-картинка) -> Sequence[OcrWord]` (подставляется в тестах: тогда tesserocr и
данные Tesseract не нужны, но `pypdfium2` нужен).

Ограничения OCR: распознаётся печатный текст (не рукопись); качество зависит от
скана (разрешение, наклон, шум) — проверяйте черновик, сверяя цены с
оригиналом; колонки, стоящие вплотную, могут склеиться в одну ячейку — тогда
помогут `--item-col/--price-col/--unit-col` или правка `.den` вручную; фото
прайсов (не PDF) не поддерживаются.

### Черновик и режимы обновления

Если `--out` не существует, создаётся черновик: комментарий-шапка, таблица
соответствий, объявление `source <id> "<название>" date "<дата>"` и строки
`price ... from <id>` с комментариями-оригиналами. Черновик сразу разбирается
`parser.parse`, число `price` в нём равно числу импортированных строк; дальше
его можно править вручную и использовать с `report` (дописав `yield`, `norm`,
`rule`).

Если `--out` существует (или явно задан `--merge`):

* `--merge` (по умолчанию для существующего файла) — импортированные item
  обновляют свои `price` **на месте** (заменяются только сумма и единица;
  комментарий, отступы, переводы строк и BOM сохраняются); новые item
  дописываются в конец блока `price`; `norm`, `yield`, `rule`, `round`,
  `check`, комментарии и `price`, которых нет в таблице (ручные цены), не
  трогаются;
* `--add-only` — добавляются только новые item, существующие `price` не
  изменяются (в сводке — `Без изменений`);
* `--dry-run` — печатается план (added/updated/unchanged, для обновлений —
  `item: было per unit → стало per unit (строка N)`), файл не пишется (новый
  черновик тоже не создаётся).

Коллизия `source id`: если `source <id>` уже объявлен в `--out`, остаётся
существующее объявление (название и дата **не меняются**), в stdout печатается
предупреждение `Внимание: source '<id>' уже объявлен (строка N): существующее
название и дата сохранены, новые price ссылаются на него`; новые `price`
ссылаются на этот source. Нужны другое название или дата — выберите другой
`--source` или поправьте `source` вручную.

При ошибках файлы не портятся: существующий `--out` обязан разбираться
парсером (иначе код 1 и файл не тронут), а сгенерированный текст проверяется
`parse` до записи.

### Вывод и коды возврата

stdout (пример):

```
Импорт прайса: price.csv
Источник: market3 — "Прайс из price.csv" (date 2026-12-19)
Импортировано: 4 из 5
Пропущено: 1
  строка 5: неизвестная единица: упак | ["Сахар", "80,00", "упак"]
Режим: merge
Обновлён: examples/market3.den
Добавлено price: 1
Обновлено price: 1
  govyadina_kg: 45,90 per kg → 52,00 per kg (строка 2)
Без изменений: 2
```

Коды возврата:

* `0` — всё импортировано;
* `2` — есть пропущенные строки (файл `.den` всё равно создаётся или
  обновляется; причины и сырые значения — в stdout), либо PDF — скан, а `--ocr`
  не задан: тогда в stdout только `PDF без текстового слоя, нужен OCR (повторите
  с --ocr)`, файл не создаётся и не меняется; либо `--ocr` не распознал текст ни
  на одной странице: stdout `PDF: OCR не распознал текст ни на одной странице`,
  файл не пишется;
* `1` — фатальная ошибка (нет файла, формат, колонки, аргументы, конфликт
  режимов, `--ocr` не для `.pdf`/`--ocr-lang` без `--ocr`, нет
  tesserocr/`pypdfium2`/данных Tesseract при `--ocr`, битый существующий
  `.den`); сообщение — в stderr, файл не тронут.

Python API: `importers.import_table(..., aliases=None) -> ImportResult`,
`importers.import_pdf(..., ocr=False, ocr_lang=None, ocr_dpi=300,
ocr_engine=None) -> ImportResult` (`prices: list[ImportedPrice]` со слагом,
оригиналом, `Money`/`Unit`/`row_no`, `via_alias`, `skipped: list[SkippedRow]` с
причиной и сырыми значениями); `importers.apply_aliases(result, aliases)`,
`importers.normalize_aliases(...)`; OCR-функции — в разделе «Импорт PDF-сканов
(OCR)»; `import_prices.new_draft_update(...)`, `plan_merge(...)`,
`format_new_draft(...)`, `format_import_summary(...)`.
