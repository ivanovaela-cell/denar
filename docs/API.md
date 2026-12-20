# Python API и модули пакета `denar`

## Модули Python-пакета `denar`

| Модуль          | Назначение                                                        |
|-----------------|-------------------------------------------------------------------|
| `money.py`      | `Money`: int копеек, `parse`, формат `100,55`, арифметика.         |
| `units.py`      | `Unit`, `Qty`, `Rate`, проверка размерностей.                      |
| `parser.py`     | Парсер `.den` в AST (включая `alias`) с номерами строк; ошибки с номером строки. |
| `evaluator.py`  | Вычисление `rule`, проверка единиц, `round`, `check`.              |
| `provenance.py` | `source`, `from`, `trace`.                                         |
| `compare.py`    | Сравнение источников: `compare_sources`, `DiffResult`, `ItemDiff`. |
| `report.py`     | Текстовый отчёт, diff, Excel (`cost`, `trace`, `checks`, `diff`), CLI. |
| `importers.py`  | Импорт прайсов CSV/XLSX/PDF (+ OCR сканов): `import_table`, `import_pdf`, `ocr_rows`, слаги, `alias`, алиасы единиц. |
| `import_prices.py` | CLI импорта прайса (CSV/XLSX/PDF, скан — `--ocr`) в черновик `.den`: merge/add-only/dry-run. |
| `cli.py`        | Единая команда `denar` (`import`, `report`, `compare`, `check`, `doctor`, `gui`, `version`), мастер импорта и меню. |
| `gui.py`        | Окно расчёта в браузере: локальный сервер `127.0.0.1` (stdlib `http.server`), `calculate`, `excel_report`, `inspect_den`, `serve`, `self_test`, CLI `denar gui`. |
| `_gui_page.py`  | HTML-страница окна расчёта (`PAGE_TEMPLATE` → `denar.gui.PAGE_HTML`): стили и скрипт встроены, внешних ресурсов нет. |
| `_console.py`   | `setup_console()`: UTF-8-вывод CLI в консоли Windows (кодовая страница 65001, `reconfigure`). |

## Запуск

Команда `denar` (все команды и коды возврата — в [CLI.md](CLI.md)) или модули
напрямую; из корня проекта:

```
python -m pytest
python -m denar report examples/borscht.den
python -m denar report examples/borscht.den --source market2
python -m denar report examples/borscht.den --dish borscht --excel borscht.xlsx
python -m denar report examples/borscht.den --compare market market2
python -m denar report examples/borscht.den --compare market market2 --excel diff.xlsx
python -m denar gui --no-browser        # окно расчёта в браузере (адрес — в консоль)
python -m denar gui --self-test         # проверка серверной части без браузера
python -m denar import прайс.csv --source market3 --out examples/market3.den --skip-rows 1
python -m denar import examples/sample_price.pdf --source market4 --out examples/market4.den --skip-rows 1
python -m denar import examples/sample_scan.pdf --source market5 --out examples/market5.den --skip-rows 1 --ocr
```

Обратная совместимость: `python -m denar.report ...` и
`python -m denar.import_prices ...` работают как раньше — аргументы и коды
возврата те же.

## Python API

* расчёт: `denar.parser.parse_file(path)` →
  `denar.evaluator.evaluate(program, source=None, dish=None)` → `EvaluationResult`;
* отчёты: `denar.report.format_text_report`, `write_excel_report`,
  `denar.compare.compare_sources`, `format_compare_report`,
  `write_excel_compare_report`;
* импорт: `denar.importers.import_table`, `import_pdf` (подробно —
  [IMPORT.md](IMPORT.md));
* окно расчёта: `denar.gui.calculate(payload)` → JSON-ответ (`{"ok": true,
  "report": ..., ...}` или `{"ok": false, "error": ...}`; запрос — `den`/`price`
  как `{"name", "b64"}`, `source_id`, `skip_rows`, `ocr`, `dish`, `source`,
  `compare_a`, `compare_b`), `denar.gui.excel_report(payload)` → `(bytes, имя)`,
  `denar.gui.inspect_den(text)` → блюда/источники/позиции,
  `denar.gui.create_server(port=0)` и `denar.gui.serve(...)`;
* CLI из кода: `denar.cli.main(argv)` (коды 0 / 1 / 2), `denar.report.main(argv)`,
  `denar.import_prices.main(argv)`, `denar.gui.main(argv)`.
