# Сторонние компоненты

Denar распространяется под лицензией MIT (см. [LICENSE](LICENSE)). В портативную
сборку для Windows (`denar-*-win64.zip`) входят перечисленные ниже компоненты;
каждый распространяется под собственной лицензией. Тексты лицензий — в
репозиториях компонентов.

## В портативной сборке для Windows

| Компонент | Лицензия | Назначение |
|-----------|----------|------------|
| [Python](https://www.python.org/) (embeddable package) | PSF-2.0 | интерпретатор |
| [openpyxl](https://foss.heptapod.net/openpyxl/openpyxl) | MIT | чтение `.xlsx` и Excel-отчёты |
| [et_xmlfile](https://foss.heptapod.net/openpyxl/et_xmlfile) | MIT | зависимость openpyxl |
| [pdfplumber](https://github.com/jsvine/pdfplumber) | MIT | PDF с текстовым слоем |
| [pdfminer.six](https://github.com/pdfminer/pdfminer.six) | MIT | зависимость pdfplumber |
| [charset-normalizer](https://github.com/jawah/charset_normalizer) | MIT | зависимость pdfminer.six |
| [cryptography](https://github.com/pyca/cryptography) | Apache-2.0 OR BSD-3-Clause | зависимость pdfminer.six |
| [Pillow](https://python-pillow.org/) | MIT-CMU (HPND) | картинки страниц для OCR |
| [pypdfium2](https://github.com/pypdfium2-team/pypdfium2) | Apache-2.0 / BSD-3-Clause | рендер страниц PDF |
| [PDFium](https://pdfium.googlesource.com/pdfium/) | BSD-3-Clause | движок рендера (внутри pypdfium2) |
| [tesserocr](https://github.com/sirfz/tesserocr) | MIT | OCR через Tesseract |
| [cffi](https://github.com/python-cffi/cffi) | MIT | зависимость tesserocr |
| [pycparser](https://github.com/eliben/pycparser) | BSD-3-Clause | зависимость cffi |
| [Tesseract OCR](https://github.com/tesseract-ocr/tesseract) (libtesseract) | Apache-2.0 | распознавание текста |
| [tessdata_best](https://github.com/tesseract-ocr/tessdata_best) `rus.traineddata` | Apache-2.0 | русский язык OCR |
| [tessdata_fast](https://github.com/tesseract-ocr/tessdata_fast) `eng.traineddata` | Apache-2.0 | английский язык OCR |

## Только для разработки и тестов

| Компонент | Лицензия | Назначение |
|-----------|----------|------------|
| [pytest](https://github.com/pytest-dev/pytest) | MIT | тесты |
| [reportlab](https://pypi.org/project/reportlab/) | BSD-3-Clause | генерация примеров PDF в тестах |

## Замечания

* Ядро Denar (расчёт, `.den`, текстовый отчёт, CSV) не требует ни одной сторонней
  библиотеки — перечисленные пакеты подключаются только для Excel, PDF и OCR.
* При распространении сборки сохраняйте уведомления об авторских правах
  компонентов из таблиц выше.
