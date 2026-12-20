"""Запуск единой команды: ``python -m denar`` (то же, что ``denar``)."""

import sys

from .cli import main

if __name__ == "__main__":  # pragma: no cover - запуск как модуля
    sys.exit(main())
