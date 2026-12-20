"""Читаемый вывод CLI в консоли Windows: переключаем её на UTF-8.

Проблема: при выводе в канал (пайп, ``| Out-File``, ``> file``) Python кодирует
текст в кодировку локали (на русской Windows — cp1251), а PowerShell 5.1 читает
байты как cp866 — кириллица превращается в «кракозябры». При прямом выводе в
консоль Python пишет Unicode (``WriteConsoleW``) и всё видно нормально, но
``reconfigure`` + переключение кодовой страницы консоли на 65001 делают вывод
корректным в любом случае — без установки библиотек и без прав администратора.
"""

from __future__ import annotations

import sys

__all__ = ["setup_console"]

#: Кодовая страница консоли для UTF-8 (как ``chcp 65001``).
_UTF8_CODEPAGE = 65001

#: Кодировка, в которую переключаются ``stdout``/``stderr``.
_UTF8 = "utf-8"


def setup_console() -> None:
    """Делает вывод CLI читаемым: на Windows переключает консоль на UTF-8.

    * ``SetConsoleOutputCP(65001)`` / ``SetConsoleCP(65001)`` — кодовая
      страница окна консоли (аналог ``chcp 65001``, действует только на это
      окно до его закрытия);
    * ``sys.stdout.reconfigure(encoding="utf-8", errors="replace")`` и то же
      для ``sys.stderr`` — вывод в пайпы и файлы идёт в UTF-8; символ, которого
      нет в шрифте или кодировке, заменяется, а не роняет программу.

    Ничего не устанавливает, не требует прав и не падает: любая ошибка
    (нет консоли, потоки подменены тестами и т. п.) тихо игнорируется.
    На не-Windows меняется только кодировка потоков (если ``reconfigure`` есть).
    """
    if sys.platform == "win32":
        try:
            import ctypes

            kernel32 = ctypes.windll.kernel32
            kernel32.SetConsoleOutputCP(_UTF8_CODEPAGE)
            kernel32.SetConsoleCP(_UTF8_CODEPAGE)
        except Exception:  # pragma: no cover - зависит от окружения
            pass
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(encoding=_UTF8, errors="replace")
        except Exception:  # pragma: no cover - зависит от окружения
            pass
