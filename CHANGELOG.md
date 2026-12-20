# История изменений

Формат — [Keep a Changelog](https://keepachangelog.com/ru/1.1.0/),
версии — [семантическое версионирование](https://semver.org/lang/ru/).

## [0.1.0] — 2026-12-20

Первая публичная версия.

### Добавлено

* **Язык `.den`** — декларативное описание прайсов, норм и калькуляций: `source`,
  `price`, `yield`, `norm`, `rule`, `round`, `check`, `alias`; парсер с номерами
  строк и понятными ошибками (`denar.parser`).
* **Расчёт себестоимости** (`denar.evaluator`): деньги в копейках (целые числа),
  half-up-округление, явный `round` (0–2 знака), проверка размерностей
  (`kg`, `l`, `pcs`, `portion`), `check` с сообщением пользователя.
* **Провенанс** (`denar.provenance`): `trace` — шаг на каждую позицию, итог,
  `round`, `check` и партию; у каждой цены виден источник.
* **Сравнение источников** (`denar.compare`): `compare_sources` → `DiffResult`,
  дельты по позициям, порции и партии.
* **Отчёты** (`denar.report`): текстовый отчёт и Excel (листы `cost`, `trace`,
  `checks`, `diff`), CLI `denar report --compare`.
* **Импорт прайсов** (`denar.importers`): CSV (UTF-8/BOM/cp1251, `;` или `,`),
  XLSX (openpyxl), PDF с текстовым слоем (pdfplumber), сканы PDF через OCR
  (tesserocr + pypdfium2, 300 DPI, русский + английский); эвристика колонок,
  нормализация цен и единиц (`г`/`мл` × 1000), ASCII-слаги, словарь `alias`.
* **Черновики и обновление** (`denar.import_prices`): создание `.den`, `--merge`
  (обновление на месте), `--add-only`, `--dry-run`, сохранение ручных правок и
  комментариев.
* **Единая команда `denar`** (`denar.cli`): `import`, `report`, `compare`,
  `check`, `doctor`, `version`; мастер импорта с вопросами по-русски (`denar
  import` без аргументов) и меню при запуске без аргументов; обратная
  совместимость `python -m denar.report` / `python -m denar.import_prices`.
* **Читаемый вывод в консоли Windows** (`denar._console`): кодовая страница
  65001 и UTF-8 для `stdout`/`stderr`.
* **Упаковка**: `pyproject.toml` (PEP 621, extras `[excel]`, `[pdf]`, `[ocr]`,
  `[all]`, `[dev]`), лицензия MIT, `THIRD_PARTY_NOTICES.md`, документация в
  `docs/`, `CHANGELOG.md`.
* **Портативная сборка для Windows** (`scripts/build_windows.py`): embeddable
  Python + пакет + зависимости + данные Tesseract + `Denar.cmd` →
  `denar-0.1.0-win64.zip`.
* **Тесты**: 541 тест (`pytest`).
