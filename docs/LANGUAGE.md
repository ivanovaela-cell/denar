# Язык .den: расчёт себестоимости

Denar — декларативный язык для расчёта себестоимости блюд и изделий (MVP).
Описание составлено так, чтобы расчёт был проверяемым: деньги хранятся в копейках,
единицы измерения проверяются, а у каждой цены и каждого итога есть происхождение
(провенанс): из какого источника взята цена и как получено значение.

Файлы языка — `*.den`, кодировка UTF-8. Синтаксис построчный: одно утверждение на
строку, `#` начинает комментарий до конца строки, пустые строки игнорируются.

## Типы

| Тип       | Описание                                                                 |
|-----------|--------------------------------------------------------------------------|
| `Money`   | Деньги. Внутри — целое число копеек (`int`). Литерал: `100,55` или `100.55` (не более 2 знаков после разделителя). Вывод: `100,55`. |
| `Unit`    | Единица измерения: `kg` (кг), `l` (л), `pcs` (шт), `portion` (порция).    |
| `Qty`     | Количество: число + единица, например `0,150 kg`, `10 portion`.          |
| `Rate`    | Цена за единицу: `Money` + `Unit`, например `45,90 per kg`.              |
| Провенанс | У цены — источник `from <source>`, у вычисленного значения — `trace`.     |

## Арифметика и округление

* `Money + Money -> Money`, `Money - Money -> Money` — точно, в копейках.
* `Money * scalar -> Money`, `Money / scalar -> Money` (скаляр — `int` или
  `Decimal`; `float` не принимается, чтобы не было двоичных погрешностей) — результат
  округляется до копейки по правилу **half-up** (0,5 копейки округляется вверх).
  Деление на ноль — ошибка.
* `Money * Money`, `Money / Money`, `Money + scalar` и прочие несовместимые
  комбинации — ошибка типа (`DenarTypeError`).
* `Rate * Qty -> Money` — только если единицы цены и количества совпадают.
* `Money / Qty -> Rate` — единица результата равна единице `Qty`.
* `Qty + Qty`, `Qty - Qty` — только при одинаковых единицах; `Qty * scalar`,
  `Qty / scalar` допустимы.
* **Округление в языке только явное.** Фиксированная копеечная арифметика `Money`
  (half-up при умножении/делении на скаляр) — это часть модели денег, а не
  дополнительное округление. Любое другое округление задаётся директивой
  `round <dish> <digits>`: итог правила округляется half-up до `digits` знаков после
  запятой (`0` — до рублей, `2` — до копеек), и шаг `round` попадает в `trace`.
  Без `round` итог выводится как есть — с точностью до копейки.

## Единицы измерения

Совместимость единиц проверяется при вычислении:

* единица `price <item> ... per <unit>` обязана совпадать с единицей
  `norm <dish> <item> <qty>` (иначе ошибка с номером строки);
* `yield` должен быть в `portion`;
* `check` сравнивает себестоимость порции (`Money`) с деньгами.

## Провенанс

* `source <id> "<название>" [date "<YYYY-MM-DD>"]` объявляет источник цены.
* `price ... from <source>` привязывает цену к источнику (`from`).
* Каждая статья расчёта и итог несут `trace` — цепочку шагов вида
  `norm × price from source = сумма`, а также шаги `round` и `check`.
* В Python-API `trace(value)` возвращает читаемую цепочку, а `report` печатает её
  в текстовом отчёте и выгружает на лист Excel `trace`.

## Синтаксис `.den`

```
source <id> "<название>" [date "<YYYY-MM-DD>"]
price  <item> <money> per <unit> from <source>
yield  <dish> <qty>                       # сколько порций получается из партии
norm   <dish> <item> <qty> per portion    # норма закладки на 1 порцию
rule   <dish> = sum(<item>, <item>, ...)  # себестоимость порции
round  <dish> <digits>                    # явное округление итога (0..2)
check  <dish> <op> <money> ["сообщение"]  # op: < <= > >= == !=
alias  "<оригинал из прайса>" = <item>   # словарь для импорта прайсов
```

Семантика:

* `source` должен быть объявлен до первого `price`, который на него ссылается;
  иначе `DenarSyntaxError` с номером строки `price`.
* `rule` вычисляет себестоимость одной порции:
  `cost = Σ price(item) × norm(dish, item)` по перечисленным `item`.
* Для каждого `item` из `rule` должны существовать `norm` этого блюда и `price`;
  недостающие/лишние данные — ошибка с номером строки (`DenarNormError` для
  `norm`, `DenarSourceError` для `price`).
* Если один `item` имеет цены из разных `source`, по умолчанию (`source=None`)
  берётся первая объявленная цена; оценка с параметром `source="<id>"` берёт цену
  из указанного источника. Если для `item` из `rule` нет цены в выбранном
  `source` — `DenarSourceError` с номером строки `rule` (в сообщении — имя `item`
  и `source`); тихого отката на другой `source` нет. Использованный источник
  фиксируется в провенансе (`ItemCost.source_id`) и в `trace`.
* `round` выполняется после `rule`, `check` проверяет итоговую себестоимость порции
  (после `round`). Если условие `check` ложно — ошибка `DenarCheckError` с текстом
  сообщения (или сформированным автоматически, если сообщение не указано).
  Для сравнения источников есть `evaluate(..., raise_on_check=False)`: тогда
  ложный `check` не бросает исключение, а возвращается в `result.checks` как
  `CheckResult(ok=False)` (шаг `trace` помечается «не выполнено»).
* Себестоимость партии = себестоимость порции × `yield`.
* `alias` — словарь соответствий для импорта прайсов (`"<оригинал из прайса>"` ->
  `item`); на вычисления (`evaluate`, `report`) не влияет и `item` не объявляет.
  Подробности — в разделе «Словарь соответствий (alias)».

## Пример: `examples/borscht.den`

```
# Себестоимость борща (пример из README)
source market  "Рынок, 15.01.2026" date "2026-01-15"
source market2 "Рынок, 01.02.2026 (новая цена муки)" date "2026-02-01"

price beef         520,00 per kg from market
price potato        35,00 per kg from market
price beetroot      28,00 per kg from market
price cabbage       30,00 per kg from market
price carrot        32,00 per kg from market
price onion         40,00 per kg from market
price tomato_paste 380,00 per kg from market
price oil          180,00 per l  from market
price salt          15,00 per kg from market
price water          5,00 per l  from market
price flour         45,90 per kg from market

price beef         520,00 per kg from market2
price potato        35,00 per kg from market2
price beetroot      28,00 per kg from market2
price cabbage       30,00 per kg from market2
price carrot        32,00 per kg from market2
price onion         40,00 per kg from market2
price tomato_paste 380,00 per kg from market2
price oil          180,00 per l  from market2
price salt          15,00 per kg from market2
price water          5,00 per l  from market2
price flour         52,00 per kg from market2

yield borscht 10 portion

norm borscht beef         0,150 kg per portion
norm borscht potato       0,200 kg per portion
norm borscht beetroot     0,150 kg per portion
norm borscht cabbage      0,100 kg per portion
norm borscht carrot       0,050 kg per portion
norm borscht onion        0,050 kg per portion
norm borscht tomato_paste 0,030 kg per portion
norm borscht oil          0,010 l  per portion
norm borscht salt         0,005 kg per portion
norm borscht water        0,300 l  per portion
norm borscht flour        0,050 kg per portion

rule borscht = sum(beef, potato, beetroot, cabbage, carrot, onion, tomato_paste, oil, salt, water, flour)
round borscht 2
check borscht <= 130,00 "Себестоимость порции борща не должна превышать 130 руб"
```

Ожидаемый результат для источника `market` (первая цена муки):

* `salt`: `15,00 × 0,005 = 0,075` → `0,08` (half-up до копейки);
* `flour`: `45,90 × 0,050 = 2,295` → `2,30`;
* итог на порцию: `112,88`, на партию (10 порций): `1128,80`; `check` проходит.

`market2` — полный прайс того же рынка: все цены совпадают с `market`, изменена
только мука (`52,00` вместо `45,90`). При оценке с `source="market2"` мука стоит
`52,00 × 0,050 = 2,60`, итог `113,18` на порцию (`1131,80` на партию), изменение
`+0,30` на порцию (`+3,00` на партию).

## Сравнение источников (diff)

`compare_sources(program, source_a, source_b, dish=None) -> DiffResult` (модуль
`denar.compare`) сравнивает себестоимость блюда между двумя источниками цен:

* `DiffResult`: `dish`, `source_a`, `source_b`, `items: list[ItemDiff]`,
  `total_a`, `total_b`, `delta_total_per_portion`, `delta_total_batch`,
  `batch_a`, `batch_b`, `checks_a`, `checks_b`, `changed_count`,
  `unchanged_count`, `yield_qty`;
* `ItemDiff`: `item`, `price_a`, `price_b`, `delta_price` (за единицу),
  `cost_a`, `cost_b`, `delta_cost`, `changed`;
* `delta = B - A` (новое минус старое), знак сохраняется: `+0,30` / `-1,20`;
* одинаковые `source_a` и `source_b` — `DenarEvalError`; нет цены `item` в одном
  из источников — `DenarSourceError` (как в `evaluate`); каждый источник
  считается отдельно с `raise_on_check=False`, поэтому переставший проходить
  `check` не роняет сравнение, а виден в `checks_a`/`checks_b` (`ok=False`);
* текстовый отчёт — `format_compare_report(diff)` (колонки выровнены, Δ со
  знаком, `[OK]`/`[FAIL]` по источникам), Excel —
  `write_excel_compare_report(diff, path)` (листы `diff` и `checks`; дельты —
  числа с форматом `0.00`).

```
denar report examples/borscht.den --compare market market2
denar report examples/borscht.den --compare market market2 --excel diff.xlsx
```

Для `borscht` `market -> market2` изменилась одна позиция из 11 — `flour`
(`45,90 → 52,00`, Δ `+6,10`; стоимость `2,30 → 2,60`, Δ `+0,30`); итог на порцию
`112,88 → 113,18` (Δ `+0,30`), партия `1128,80 → 1131,80` (Δ `+3,00`); `check`
проходит в обоих источниках.

## Ограничения MVP

* Одно выражение `rule` на блюдо, только `sum(...)` без коэффициентов.
* Единицы: `kg`, `l`, `pcs`, `portion`.
* `Money / Qty -> Rate` округляет до копейки half-up; обратное `Rate * Qty`
  может терять до 1 копейки на единицу — известное ограничение MVP.
* Excel-выгрузка и чтение `.xlsx`-прайсов требуют `openpyxl` (см. `requirements.txt`).
* Импорт прайсов читает `.csv`, `.txt`, `.tsv`, `.xlsx` и `.pdf` (требуется `pdfplumber`);
  PDF-сканы распознаются с `--ocr` (нужны `tesserocr`, `pypdfium2` и данные
  Tesseract `rus`/`eng` — см. «Импорт PDF-сканов (OCR)»); без `--ocr` скан даёт
  `skipped` с причиной `PDF без текстового слоя (нужен OCR)`. Качество OCR
  зависит от скана, распознаётся только печатный текст; фото прайсов (не PDF)
  не поддерживаются.
* Импорт создаёт только `price`-строки: `yield`, `norm`, `rule`, `round`,
  `check` по-прежнему пишутся в `.den` вручную.
