# Denar — себестоимость блюд без ручной арифметики

Denar считает себестоимость блюд и изделий по прайсам поставщиков и выгружает
калькуляцию в Excel. Прайс из Excel, CSV или PDF (в том числе скан — OCR)
превращается в цены, расчёт идёт в копейках без ошибок округления, а у каждого
числа видно происхождение: из какого прайса взята цена и как получен итог.

Всё работает локально на компьютере бухгалтера: интернет не нужен, установка не
нужна (версия для Windows — один zip), права администратора не требуются.

[![Лицензия: MIT](https://img.shields.io/badge/лицензия-MIT-green.svg)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-blue.svg)](pyproject.toml)

## Скачать и запустить

1. [Скачайте `denar-*-win64.zip`](https://github.com/ivanovaela-cell/denar/releases/latest) из последнего релиза и
   **распакуйте** в любую папку (например, на рабочий стол).
2. Двойной щелчок по **`Denar.cmd`** — откроется меню на русском: импорт прайса,
   отчёт, сравнение, проверка. Устанавливать ничего не нужно: Python и всё
   необходимое уже внутри архива.
3. Мастер импорта спросит файл прайса, имя источника и куда сохранить, — дальше
   всё сделает сам.

Если что-то не работает — выберите в меню пункт `5` (диагностика) и приложите
вывод к обращению. Пошагово для бухгалтера — [docs/QUICKSTART.md](docs/QUICKSTART.md),
вопросы и ответы — [docs/FAQ.md](docs/FAQ.md).

## Как это выглядит

Калькуляция борща из `examples/borscht.den`:

```
$ denar report examples/borscht.den
=== Себестоимость: borscht ===
Источник: первая объявленная цена
Выход: 10 portion

Позиции:
  beef         520,00 per kg × 0,150 kg = 78,00   (market)
  potato       35,00 per kg × 0,200 kg = 7,00   (market)
  ...
  salt         15,00 per kg × 0,005 kg = 0,08   (market)
  flour        45,90 per kg × 0,050 kg = 2,30   (market)
-----
Итого на порцию: 112,88
round: 2 знака (half-up)
Партия (10 portion): 1128,80

Проверки:
  [OK] borscht <= 130,00 — "Себестоимость порции борща не должна превышать 130 руб"
       факт: 112,88
```

Импорт прайса поставщика:

```
$ denar import examples/sample_price.xlsx --source market3 --out market3.den --skip-rows 1
Импорт прайса: sample_price.xlsx
Источник: market3 — "Прайс из sample_price.xlsx" (date 2026-12-20)
Импортировано: 2 из 2
Пропущено: 0
Создан черновик: market3.den
Добавлено price: 2
```

## Что умеет

* **Импорт прайсов** — `.xlsx`, `.csv`, `.pdf` с текстовым слоем и сканы PDF
  (OCR: Tesseract, русский + английский). Наименования, цены, единицы, слаги;
  словарь `alias` («Мука в/с» → `flour`); режимы `--merge` / `--add-only` /
  `--dry-run`; повторный импорт с тем же именем источника обновляет цены на месте.
* **Точный расчёт** — деньги в копейках (целые числа), округление half-up, явное
  `round`, единицы `kg`, `l`, `pcs`, `portion` с проверкой размерностей.
* **Проверки `check`** — «себестоимость порции не выше 130 руб»: нарушение видно
  сразу, а `denar check` возвращает 0/1 для скриптов и CI.
* **Сравнение источников** — новый прайс против старого: что подорожало и на
  сколько изменились порция и партия; текстом и в Excel.
* **Отчёты** — текст и Excel (листы `cost`, `trace`, `checks`, `diff`);
  провенанс каждого шага: `price × norm = cost (source)`.
* **Без интернета** — калькуляции `.den` — обычные текстовые файлы в вашей папке.

## Команды

| Команда | Что делает |
|---------|------------|
| `denar import ФАЙЛ --source ID --out FILE.den [--skip-rows N] [--ocr]` | импорт прайса в черновик `.den` |
| `denar report FILE.den [--source ID] [--excel FILE]` | калькуляция: текст и Excel |
| `denar compare FILE.den SRC_A SRC_B` | сравнение двух источников цен |
| `denar check FILE.den` | проверка расчёта и условий `check` |
| `denar doctor` | диагностика: что установлено, работает ли OCR |
| `denar` (без аргументов) | меню на русском |

Остальные параметры и коды возврата — [docs/CLI.md](docs/CLI.md); язык `.den` —
[docs/LANGUAGE.md](docs/LANGUAGE.md).

## Документация

| Документ | О чём |
|----------|-------|
| [docs/QUICKSTART.md](docs/QUICKSTART.md) | пошагово для бухгалтера: скачать, распаковать, импортировать прайс, получить отчёт |
| [docs/CLI.md](docs/CLI.md) | все команды `denar`, мастер импорта, меню, коды возврата, запуск через `python -m` |
| [docs/LANGUAGE.md](docs/LANGUAGE.md) | язык `.den`: типы, арифметика, единицы, провенанс, синтаксис, пример борща, сравнение источников, ограничения |
| [docs/IMPORT.md](docs/IMPORT.md) | импорт прайсов: форматы и колонки, числа и единицы, слаги, `alias`, PDF, OCR, режимы, вывод и коды возврата |
| [docs/API.md](docs/API.md) | модули пакета и Python API |
| [docs/FAQ.md](docs/FAQ.md) | частые вопросы: кракозябры, OCR, «новый item», проваленный `check` |
| [docs/DEVELOPMENT.md](docs/DEVELOPMENT.md) | окружение разработчика, тесты, сборка zip и wheel, структура репозитория |
| [CHANGELOG.md](CHANGELOG.md) | история версий |

## Для разработчиков

Нужен Python 3.11+ (проверено на 3.14):

```
python -m pip install -e ".[all,dev]"
python -m pytest
python -m denar doctor
python -m denar report examples/borscht.den
```

Ядро (расчёт, `.den`, текстовый отчёт, CSV) работает без единой зависимости;
Excel — extra `[excel]`, PDF — `[pdf]`, OCR — `[ocr]` плюс данные Tesseract
(`python scripts/install_tessdata.py`). Сборка портативного архива для Windows —
`python scripts/build_windows.py`; подробности — в
[docs/DEVELOPMENT.md](docs/DEVELOPMENT.md).

## Лицензия

MIT — см. [LICENSE](LICENSE). Сторонние компоненты и их лицензии —
[THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
