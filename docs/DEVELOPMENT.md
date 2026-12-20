# Разработка: окружение, тесты, сборка

## Требования

* Python **3.11+** (проверено на 3.14; в коде используется `enum.StrEnum`);
* Windows, Linux или macOS для разработки; портативная сборка — Windows x64.

## Установка окружения

```
python -m venv .venv
.venv\Scripts\activate        # Windows;  Linux/macOS: source .venv/bin/activate
python -m pip install -e ".[all,dev]"
```

`[all,dev]` = `openpyxl`, `pdfplumber`, `pypdfium2`, `tesserocr`, `pytest`,
`reportlab` (см. `pyproject.toml`). Эквивалент без установки пакета:
`python -m pip install -r requirements.txt`.

Ядро (расчёт, `.den`, текстовый отчёт, CSV) не требует зависимостей: extras
`[excel]`, `[pdf]`, `[ocr]` включают только соответствующую возможность, а флаги
`HAS_OPENPYXL` / `HAS_PDFPLUMBER` / `HAS_TESSEROCR` / `HAS_PYPDFIUM2` позволяют
коду работать без них.

### Данные Tesseract (для OCR)

```
python scripts/install_tessdata.py
```

Скачивает `rus.traineddata` (tessdata_best) и `eng.traineddata` (tessdata_fast) в
`<окружение>/share/tessdata`; другой каталог — параметром `--dir`, либо
переменной окружения `DENAR_TESSDATA`. Без данных Tesseract OCR-тесты
пропускаются, остальные работают.

## Тесты

```
python -m pytest            # весь набор (590 тестов)
python -m pytest -q tests/test_cli.py
python -m pytest -q tests/test_gui.py   # окно расчёта: сервер, API, Excel, «Выход»
```

OCR-тесты используют настоящий Tesseract (`examples/sample_scan.pdf`) и
пропускаются, если нет `tesserocr`/`pypdfium2`/данных Tesseract. Тесты GUI
(`tests/test_gui.py`) поднимают локальный сервер в потоке и ходят в него через
`urllib` — дисплей и браузер не нужны.

Окно расчёта вживую (из корня репозитория):

```
python -m denar gui             # откроется браузер: выбор прайса, .den, «Рассчитать»
python -m denar gui --no-browser --port 8765
python -m denar gui --self-test # проверка серверной части без браузера
```

## Структура репозитория

```
denar/            пакет: money, units, parser, evaluator, provenance, compare,
                  report, importers, import_prices, cli, gui, _gui_page, _console
tests/            pytest-тесты по модулям
examples/         borscht.den и примеры прайсов (xlsx, pdf, скан pdf)
scripts/          check_borscht.py, install_tessdata.py, build_windows.py
docs/             документация (QUICKSTART, CLI, LANGUAGE, IMPORT, API, FAQ, DEVELOPMENT)
.github/          CI, релиз, шаблоны обращений
```

## Сборка

Колесо пакета (точка входа `denar`):

```
python -m pip wheel . --no-deps -w dist
```

Портативный архив для Windows (`dist/denar-0.2.1-win64.zip`):

```
python scripts/build_windows.py
python scripts/build_windows.py --lite      # без OCR: меньше размер
```

Скрипт скачивает embeddable Python (та же версия, что у текущего интерпретатора),
копирует пакет и зависимости из текущего окружения, кладёт данные Tesseract,
добавляет `Denar.cmd` (без аргументов — окно в браузере через `pythonw.exe`,
с аргументами — CLI, без окна — текстовое меню), упаковывает zip, считает
SHA256 и делает smoke-тест: `python.exe -m denar version`,
`report examples/borscht.den`, `check examples/borscht.den`,
`gui --self-test`, а без `--lite` — `import examples/sample_scan.pdf --ocr`.

Окно расчёта (`denar/gui.py`) использует только стандартную библиотеку
(`http.server`, `json`, `base64`, `webbrowser`), поэтому входит и в полный, и в
`--lite` архив. Tkinter не используется: в embeddable Python нет `_tkinter`.

## Выпуск релиза

1. Поднять `__version__` в `denar/__init__.py` и версию в `pyproject.toml`
   (берётся динамически из пакета), дописать `CHANGELOG.md`.
2. Закоммитить и поставить тег `vX.Y.Z`: workflow `release.yml` прогонит тесты,
   соберёт wheel и портативные архивы (полный и `--lite`) и приложит их к
   релизу GitHub вместе с `SHA256SUMS`.
3. CI (`ci.yml`) гоняет тесты на Windows и Ubuntu, Python 3.11 и 3.14.
