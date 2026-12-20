#!/usr/bin/env python3
"""Скачивает данные Tesseract (rus + eng) для OCR сканов PDF.

    python scripts/install_tessdata.py [--dir КАТАЛОГ] [--force]

Каталог по умолчанию — ``<окружение>/share/tessdata`` (``sys.prefix``): именно
его ищет ``denar.importers.ocr_tessdata_dir()``. Свой каталог можно задать
параметром ``--dir`` или переменной окружения ``DENAR_TESSDATA``.

Файлы: ``rus.traineddata`` — tessdata_best (точнее), ``eng.traineddata`` —
tessdata_fast (меньше). Уже скачанные файлы не перекачиваются (``--force`` —
перекачать).
"""

from __future__ import annotations

import argparse
import shutil
import sys
import urllib.request
from pathlib import Path

#: Откуда качать данные Tesseract (те же ссылки — в docs/IMPORT.md).
URLS = {
    "rus.traineddata": (
        "https://github.com/tesseract-ocr/tessdata_best/raw/main/rus.traineddata"
    ),
    "eng.traineddata": (
        "https://github.com/tesseract-ocr/tessdata_fast/raw/main/eng.traineddata"
    ),
}

#: Минимальный правдоподобный размер файла (защита от скачанной ошибки/HTML).
MIN_SIZE = 1_000_000


def default_dir() -> Path:
    """Каталог данных Tesseract текущего окружения."""
    return Path(sys.prefix) / "share" / "tessdata"


def download(name: str, url: str, target_dir: Path, *, force: bool = False) -> Path:
    """Скачивает один файл ``*.traineddata`` в ``target_dir``."""
    dest = target_dir / name
    if dest.is_file() and dest.stat().st_size >= MIN_SIZE and not force:
        print(f"  {name}: уже есть ({dest.stat().st_size // 1024} КБ)")
        return dest
    part = dest.with_name(dest.name + ".part")
    print(f"  {name}: скачиваю {url}")
    with urllib.request.urlopen(url, timeout=180) as response, part.open("wb") as out:
        shutil.copyfileobj(response, out)
    size = part.stat().st_size
    if size < MIN_SIZE:
        part.unlink()
        raise SystemExit(f"ошибка загрузки {name}: файл слишком мал ({size} байт)")
    part.replace(dest)
    print(f"  {name}: сохранён ({size // 1024} КБ)")
    return dest


def _setup_stdout() -> None:
    """UTF-8 для вывода: кириллица не должна падать на Windows-консоли и в CI."""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")


def main(argv: list[str] | None = None) -> int:
    _setup_stdout()
    parser = argparse.ArgumentParser(
        description="Скачать данные Tesseract (rus + eng) для OCR сканов PDF."
    )
    parser.add_argument(
        "--dir",
        default=None,
        metavar="КАТАЛОГ",
        help="куда положить файлы (по умолчанию <окружение>/share/tessdata)",
    )
    parser.add_argument(
        "--force", action="store_true", help="перекачать, даже если файлы уже есть"
    )
    args = parser.parse_args(argv)
    target = Path(args.dir) if args.dir else default_dir()
    target.mkdir(parents=True, exist_ok=True)
    print(f"Данные Tesseract -> {target}")
    for name, url in URLS.items():
        download(name, url, target, force=args.force)
    print("Готово. Проверка: denar doctor (или python -m denar doctor).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
