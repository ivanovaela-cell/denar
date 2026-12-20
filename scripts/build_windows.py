#!/usr/bin/env python3
"""Сборка портативного архива Denar для Windows: Python внутри, установка не нужна.

    python scripts/build_windows.py [--lite] [--out DIR] [--no-smoke]

Порядок:

1. embeddable Python (официальный zip с python.org, та же версия, что у текущего
   интерпретатора) скачивается в ``build/cache/`` один раз;
2. распаковывается в ``build/windows/denar-<версия>-win64[-lite]/python/``;
3. ``pythonXY._pth`` дополняется строкой ``Lib\\site-packages``;
4. в ``python/Lib/site-packages`` копируются пакет ``denar`` (из репозитория) и
   сторонние пакеты из текущего окружения вместе с ``*.dist-info``;
   без ``--lite`` — ещё ``tesserocr`` (+ ``tesserocr.libs``), ``cffi``,
   ``pypdfium2`` (+ ``pypdfium2_raw``) и данные Tesseract ``share/tessdata``;
5. в корень архива: ``Denar.cmd``, ``START-HERE.txt``, ``examples/``, ``docs/``,
   ``README.md``, ``LICENSE``, ``THIRD_PARTY_NOTICES.md``, ``CHANGELOG.md``;
   ``Denar.cmd`` без аргументов открывает окно расчёта в браузере
   (``pythonw.exe -m denar gui``), с аргументами — CLI, без GUI — меню;
6. zip в ``dist/`` + файл ``.sha256``; 7. smoke-тест собранного ``python.exe``
   (``version``, ``report``, ``check``, ``gui --self-test``, а без ``--lite`` —
   импорт скана с OCR).

Сеть нужна только для скачивания embeddable Python (и данных Tesseract, если их
нет в текущем окружении). Сообщения — по-английски (ASCII), чтобы сборка
одинаково читалась в любой консоли.
"""

from __future__ import annotations

import argparse
import hashlib
import os
import shutil
import subprocess
import sys
import urllib.request
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from denar import __version__  # noqa: E402

PY_VERSION = "{}.{}.{}".format(*sys.version_info[:3])
EMBED_URL = (
    f"https://www.python.org/ftp/python/{PY_VERSION}/"
    f"python-{PY_VERSION}-embed-amd64.zip"
)
SITE = Path(sys.prefix) / "Lib" / "site-packages"

#: Пакеты для Excel и PDF — нужны в обоих вариантах архива.
COMMON_PACKAGES = [
    "openpyxl",
    "et_xmlfile",
    "pdfplumber",
    "pdfminer",
    "PIL",
    "charset_normalizer",
    "cryptography",
]

#: Пакеты для OCR — только без --lite.
OCR_PACKAGES = [
    "tesserocr",
    "tesserocr.libs",
    "cffi",
    "pycparser",
    "pypdfium2",
    "pypdfium2_raw",
    "pypdfium2_cfg",
]

#: Отдельные файлы верхнего уровня для OCR (cffi: _cffi_backend*.pyd).
OCR_TOP_FILES = ["_cffi_backend*.pyd"]

#: Каталог пакета -> префикс dist-info (для версий в denar doctor).
DIST_PREFIXES = {
    "openpyxl": "openpyxl",
    "et_xmlfile": "et_xmlfile",
    "pdfplumber": "pdfplumber",
    "pdfminer": "pdfminer_six",
    "PIL": "pillow",
    "charset_normalizer": "charset_normalizer",
    "cryptography": "cryptography",
    "tesserocr": "tesserocr",
    "cffi": "cffi",
    "pycparser": "pycparser",
    "pypdfium2": "pypdfium2",
}

#: Данные Tesseract: язык -> URL (те же, что в scripts/install_tessdata.py).
TESSDATA_URLS = {
    "rus.traineddata": (
        "https://github.com/tesseract-ocr/tessdata_best/raw/main/rus.traineddata"
    ),
    "eng.traineddata": (
        "https://github.com/tesseract-ocr/tessdata_fast/raw/main/eng.traineddata"
    ),
}

#: Файлы, которые не тащим в архив.
IGNORE = shutil.ignore_patterns("__pycache__", "*.pyc", "*.pyo")

#: Лаунчер в корне архива: двойной щелчок (без аргументов) -> окно расчёта в
#: браузере (``denar gui`` через ``pythonw.exe``, без окна консоли); аргументы
#: (report/check/doctor/version…) пробрасываются в CLI как раньше. Если GUI
#: недоступен (нет pythonw.exe или ``denar.gui`` не импортируется) — текстовое
#: меню. Файл пишется в UTF-8 (после ``chcp 65001`` кириллица читается в cmd).
LAUNCHER = (
    "@echo off\r\n"
    "chcp 65001 >nul\r\n"
    "setlocal\r\n"
    'set "PYTHONUTF8=1"\r\n'
    'set "DENAR_TESSDATA=%~dp0share\\tessdata"\r\n'
    'cd /d "%~dp0"\r\n'
    'if "%~1"=="" goto gui\r\n'
    '"%~dp0python\\python.exe" -m denar %*\r\n'
    "exit /b %ERRORLEVEL%\r\n"
    "\r\n"
    ":gui\r\n"
    'if not exist "%~dp0python\\pythonw.exe" goto menu\r\n'
    '"%~dp0python\\python.exe" -c "import denar.gui" >nul 2>nul\r\n'
    "if errorlevel 1 goto menu\r\n"
    'start "" "%~dp0python\\pythonw.exe" -m denar gui\r\n'
    "exit /b 0\r\n"
    "\r\n"
    ":menu\r\n"
    '"%~dp0python\\python.exe" -m denar\r\n'
    "pause\r\n"
    "exit /b 0\r\n"
)

#: Шапка START-HERE.txt (дальше — текст docs/QUICKSTART.md).
START_HEADER = (
    "Denar — быстрый старт\n"
    "Двойной щелчок по Denar.cmd откроет окно расчёта в браузере. "
    "То же самое с картинками и ссылками: docs\\QUICKSTART.md\n\n"
)


def download(url: str, dest: Path, *, min_bytes: int = 1_000_000) -> Path:
    """Скачивает файл в ``dest`` (если ещё нет) и возвращает путь к нему."""
    if dest.is_file() and dest.stat().st_size >= min_bytes:
        print(f"  cached: {dest.name} ({dest.stat().st_size // 1024} KB)")
        return dest
    dest.parent.mkdir(parents=True, exist_ok=True)
    part = dest.with_name(dest.name + ".part")
    print(f"  downloading: {url}")
    with urllib.request.urlopen(url, timeout=180) as response, part.open("wb") as out:
        shutil.copyfileobj(response, out)
    if part.stat().st_size < min_bytes:
        size = part.stat().st_size
        part.unlink()
        raise SystemExit(f"download failed (too small: {size} bytes): {url}")
    part.replace(dest)
    print(f"  saved: {dest.name} ({dest.stat().st_size // 1024} KB)")
    return dest


def extract_python(embed_zip: Path, python_dir: Path) -> Path:
    """Распаковывает embeddable Python и добавляет ``Lib\\site-packages`` в ``._pth``."""
    if python_dir.exists():
        shutil.rmtree(python_dir)
    python_dir.mkdir(parents=True)
    with zipfile.ZipFile(embed_zip) as archive:
        archive.extractall(python_dir)
    pth = next(python_dir.glob("python*._pth"))
    lines = pth.read_text(encoding="utf-8").splitlines()
    if "Lib\\site-packages" not in lines:
        lines.append("Lib\\site-packages")
    pth.write_text("\r\n".join(lines) + "\r\n", encoding="utf-8", newline="")
    return python_dir / "python.exe"


def copy_package(name: str, dst_site: Path) -> None:
    """Копирует каталог пакета из текущего окружения в архив."""
    src = SITE / name
    if not src.is_dir():
        raise SystemExit(f"package not found in current environment: {src}")
    shutil.copytree(src, dst_site / name, ignore=IGNORE, dirs_exist_ok=True)


def copy_dist_info(prefix: str, dst_site: Path) -> None:
    """Копирует ``*.dist-info`` пакета (нужен для версий в ``denar doctor``)."""
    for info in SITE.glob(f"{prefix}-*.dist-info"):
        shutil.copytree(info, dst_site / info.name, ignore=IGNORE, dirs_exist_ok=True)


def prepare_tessdata(bundle: Path, cache: Path) -> Path:
    """Кладёт ``rus``/``eng`` traineddata в ``share/tessdata`` архива."""
    target = bundle / "share" / "tessdata"
    target.mkdir(parents=True, exist_ok=True)
    local = Path(sys.prefix) / "share" / "tessdata"
    for name, url in TESSDATA_URLS.items():
        dest = target / name
        if (local / name).is_file():
            shutil.copyfile(local / name, dest)
            print(f"  tessdata (local): {name} ({dest.stat().st_size // 1024} KB)")
        else:
            cached = download(url, cache / name)
            shutil.copyfile(cached, dest)
            print(f"  tessdata (downloaded): {name}")
    return target


def write_launcher(bundle: Path) -> None:
    """Пишет ``Denar.cmd`` (CRLF, UTF-8): double-click -> GUI, аргументы — дальше."""
    (bundle / "Denar.cmd").write_text(LAUNCHER, encoding="utf-8", newline="")


def write_start_here(bundle: Path) -> None:
    """Пишет ``START-HERE.txt``: шапка + docs/QUICKSTART.md (UTF-8 с BOM, CRLF)."""
    quick = (ROOT / "docs" / "QUICKSTART.md").read_text(encoding="utf-8")
    text = START_HEADER + quick.replace("\r\n", "\n")
    (bundle / "START-HERE.txt").write_text(text, encoding="utf-8-sig", newline="\r\n")


def copy_extras(bundle: Path) -> None:
    """Копирует examples/, docs/ и корневые документы в архив."""
    shutil.copytree(ROOT / "examples", bundle / "examples", ignore=IGNORE)
    shutil.copytree(ROOT / "docs", bundle / "docs", ignore=IGNORE)
    for name in ("README.md", "LICENSE", "THIRD_PARTY_NOTICES.md", "CHANGELOG.md"):
        shutil.copyfile(ROOT / name, bundle / name)


def sha256_of(path: Path) -> str:
    """SHA256 файла (hex)."""
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def make_zip(bundle: Path, out_dir: Path) -> Path:
    """Упаковывает каталог архива в ``<out_dir>/<имя>.zip`` и пишет ``.sha256``."""
    out_dir.mkdir(parents=True, exist_ok=True)
    archive = out_dir / f"{bundle.name}.zip"
    if archive.exists():
        archive.unlink()
    shutil.make_archive(
        str(out_dir / bundle.name), "zip", root_dir=bundle.parent, base_dir=bundle.name
    )
    digest = sha256_of(archive)
    sums = archive.with_name(archive.name + ".sha256")
    sums.write_text(f"{digest}  {archive.name}\n", encoding="ascii", newline="\n")
    print(f"  {archive.name}: {archive.stat().st_size / (1024 * 1024):.1f} MB")
    print(f"  sha256: {digest}")
    return archive


def smoke(bundle: Path, python_exe: Path, *, ocr: bool) -> None:
    """Smoke-тест собранного архива: запуск через встроенный ``python.exe``."""
    env = dict(os.environ)
    env["PYTHONUTF8"] = "1"
    env["DENAR_TESSDATA"] = str(bundle / "share" / "tessdata")
    for name in ("PYTHONPATH", "PYTHONHOME", "VIRTUAL_ENV"):
        env.pop(name, None)

    def run(args: list[str]) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            [str(python_exe), "-m", "denar", *args],
            cwd=bundle,
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=600,
        )

    result = run(["version"])
    if result.returncode != 0 or result.stdout.strip() != f"Denar {__version__}":
        raise SystemExit(
            f"smoke failed: version rc={result.returncode} "
            f"out={result.stdout!r} err={result.stderr!r}"
        )
    print(f"  smoke: version -> {result.stdout.strip()}")

    result = run(["report", "examples/borscht.den"])
    if result.returncode != 0 or "112,88" not in result.stdout:
        raise SystemExit(
            f"smoke failed: report rc={result.returncode} err={result.stderr!r}"
        )
    print("  smoke: report examples/borscht.den -> 112,88")

    result = run(["check", "examples/borscht.den"])
    if result.returncode != 0:
        raise SystemExit(
            f"smoke failed: check rc={result.returncode} err={result.stderr!r}"
        )
    print("  smoke: check examples/borscht.den -> exit 0")

    result = run(["gui", "--self-test"])
    if result.returncode != 0 or "gui self-test: ok" not in result.stdout:
        raise SystemExit(
            f"smoke failed: gui self-test rc={result.returncode} "
            f"out={result.stdout!r} err={result.stderr!r}"
        )
    print("  smoke: gui --self-test -> ok")

    if not ocr:
        return
    out_path = bundle.parent / "smoke_market5.den"
    out_path.unlink(missing_ok=True)
    result = run(
        [
            "import",
            "examples/sample_scan.pdf",
            "--source",
            "market5",
            "--out",
            str(out_path),
            "--skip-rows",
            "1",
            "--ocr",
        ]
    )
    if result.returncode != 0 or not out_path.is_file():
        raise SystemExit(
            f"smoke failed: ocr import rc={result.returncode} err={result.stderr!r}"
        )
    text = out_path.read_text(encoding="utf-8")
    out_path.unlink()
    if "muka_v_s" not in text or "from market5" not in text:
        raise SystemExit("smoke failed: ocr import: unexpected draft content")
    print("  smoke: import examples/sample_scan.pdf --ocr -> ok")


def build(*, lite: bool, out_dir: Path, do_smoke: bool) -> Path:
    """Собирает портативный архив; возвращает путь к zip."""
    bundle_name = f"denar-{__version__}-win64" + ("-lite" if lite else "")
    bundle = ROOT / "build" / "windows" / bundle_name
    if bundle.exists():
        shutil.rmtree(bundle)
    bundle.mkdir(parents=True)
    cache = ROOT / "build" / "cache"

    print(f"[1/6] embeddable Python {PY_VERSION}")
    embed_zip = download(EMBED_URL, cache / f"python-{PY_VERSION}-embed-amd64.zip")
    python_exe = extract_python(embed_zip, bundle / "python")

    print("[2/6] site-packages: denar + dependencies")
    dst_site = bundle / "python" / "Lib" / "site-packages"
    dst_site.mkdir(parents=True)
    shutil.copytree(ROOT / "denar", dst_site / "denar", ignore=IGNORE)
    print("  denar (repo)")
    packages = list(COMMON_PACKAGES) + ([] if lite else OCR_PACKAGES)
    for name in packages:
        copy_package(name, dst_site)
        prefix = DIST_PREFIXES.get(name)
        if prefix:
            copy_dist_info(prefix, dst_site)
        print(f"  {name}")
    if not lite:
        for pattern in OCR_TOP_FILES:
            for path in sorted(SITE.glob(pattern)):
                shutil.copyfile(path, dst_site / path.name)
                print(f"  {path.name}")

    print("[3/6] launcher and docs")
    write_launcher(bundle)
    write_start_here(bundle)
    copy_extras(bundle)

    print("[4/6] tessdata")
    if lite:
        print("  skipped (--lite)")
    else:
        prepare_tessdata(bundle, cache)

    print("[5/6] zip")
    archive = make_zip(bundle, out_dir)

    print("[6/6] smoke test")
    if do_smoke:
        smoke(bundle, python_exe, ocr=not lite)
    else:
        print("  skipped (--no-smoke)")
    print(f"done: {archive}")
    return archive


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Сборка портативного архива Denar для Windows (Python внутри)."
    )
    parser.add_argument(
        "--lite", action="store_true", help="без OCR (tesserocr/pypdfium2/tessdata)"
    )
    parser.add_argument(
        "--out",
        default=str(ROOT / "dist"),
        metavar="DIR",
        help="куда положить zip (по умолчанию dist/)",
    )
    parser.add_argument(
        "--no-smoke", action="store_true", help="не запускать smoke-тест архива"
    )
    args = parser.parse_args(argv)
    build(lite=args.lite, out_dir=Path(args.out), do_smoke=not args.no_smoke)
    return 0


if __name__ == "__main__":
    sys.exit(main())
