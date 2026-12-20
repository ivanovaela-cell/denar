"""Тесты единой команды denar (denar.cli): диспетчер, меню, мастер, doctor."""

from __future__ import annotations

import platform
import subprocess
import sys
from collections.abc import Callable
from pathlib import Path

import pytest

from denar import __version__, _console, cli
from denar.importers import HAS_OPENPYXL
from denar.report import main as report_main

ROOT = Path(__file__).resolve().parents[1]
EXAMPLES = ROOT / "examples"
BORSCHT = EXAMPLES / "borscht.den"

#: Мини-.den без check — для проверки «проверять нечего».
NO_CHECK_DEN = (
    'source s "Тест" date "2026-01-15"\n'
    "price flour 45,90 per kg from s\n"
    "yield dish 10 portion\n"
    "norm dish flour 0,050 kg per portion\n"
    "rule dish = sum(flour)\n"
)

#: Мини-.den с заведомо ложным check: 45,90 × 0,050 = 2,30 > 1,00.
FAIL_CHECK_DEN = NO_CHECK_DEN + 'check dish <= 1,00 "дешевле рубля"\n'


def _answers(values: list[str]) -> Callable[[str], str]:
    """Функция-«ввод» для мастера/меню: ответы по порядку, затем EOF."""
    queue = iter(values)

    def ask(prompt: str) -> str:
        try:
            return next(queue)
        except StopIteration:
            raise EOFError

    return ask


def _collector() -> tuple[list[str], Callable[[str], None]]:
    """Список строк + функция вывода ``output_fn`` для мастера/меню."""
    lines: list[str] = []
    return lines, lines.append


# --- диспетчер: справка, версия, неизвестная команда, запуск без аргументов


def test_help_lists_commands(capsys):
    for args in (["--help"], ["-h"], ["help"]):
        code = cli.main(args)
        out = capsys.readouterr().out
        assert code == 0
        for word in ("import", "report", "compare", "check", "doctor", "version"):
            assert word in out
        assert "denar import" in out
        assert f"Denar {__version__}" in out


def test_version_flags(capsys):
    for args in (["--version"], ["-V"], ["version"]):
        assert cli.main(args) == 0
        assert capsys.readouterr().out == f"Denar {__version__}\n"


def test_unknown_command(capsys):
    code = cli.main(["frobnicate"])
    captured = capsys.readouterr()
    assert code == 2
    assert "неизвестная команда 'frobnicate'" in captured.err
    assert "import, report, compare, check, doctor, version" in captured.err
    assert "denar --help" in captured.err
    assert captured.out == ""


def test_no_args_non_interactive_prints_usage(capsys, monkeypatch):
    monkeypatch.setattr(cli, "_is_interactive", lambda: False)
    assert cli.main([]) == 0
    out = capsys.readouterr().out
    assert "Команды:" in out
    assert "denar import" in out


def test_no_args_interactive_runs_menu(monkeypatch):
    monkeypatch.setattr(cli, "_is_interactive", lambda: True)
    calls: list[str] = []
    monkeypatch.setattr(cli, "run_menu", lambda: calls.append("menu") or 7)
    assert cli.main([]) == 7
    assert calls == ["menu"]


def test_if_interactive_true_with_tty(monkeypatch):
    class _Tty:
        def isatty(self) -> bool:
            return True

    monkeypatch.setattr(cli.sys, "stdin", _Tty())
    monkeypatch.setattr(cli.sys, "stdout", _Tty())
    assert cli._is_interactive() is True


def test_if_interactive_false_without_tty(monkeypatch):
    class _NoTty:
        def isatty(self) -> bool:
            return False

    monkeypatch.setattr(cli.sys, "stdin", _NoTty())
    monkeypatch.setattr(cli.sys, "stdout", _NoTty())
    assert cli._is_interactive() is False


def test_if_interactive_handles_streams_without_isatty(monkeypatch):
    monkeypatch.setattr(cli.sys, "stdin", object())
    monkeypatch.setattr(cli.sys, "stdout", object())
    assert cli._is_interactive() is False


def test_python_m_denar_version():
    result = subprocess.run(
        [sys.executable, "-m", "denar", "version"],
        cwd=ROOT,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
    )
    assert result.returncode == 0
    assert result.stdout.strip() == f"Denar {__version__}"


def test_module_cli_prog_names_unchanged(capsys):
    """Обратная совместимость: python -m denar.report / .import_prices как были."""
    import denar.import_prices as import_prices_module
    import denar.report as report_module

    with pytest.raises(SystemExit) as excinfo:
        import_prices_module.main(["--help"])
    assert excinfo.value.code == 0
    assert "python -m denar.import_prices" in capsys.readouterr().out
    with pytest.raises(SystemExit) as excinfo:
        report_module.main(["--help"])
    assert excinfo.value.code == 0
    assert "python -m denar.report" in capsys.readouterr().out


# --- denar doctor -----------------------------------------------------------


def test_doctor_prints_environment(capsys):
    assert cli.main(["doctor"]) == 0
    out = capsys.readouterr().out
    assert f"Denar {__version__} — диагностика окружения" in out
    assert f"Python: {platform.python_version()}" in out
    for name in ("openpyxl", "pdfplumber", "pypdfium2", "tesserocr"):
        assert name in out
    assert "Данные Tesseract:" in out
    assert "OCR:" in out


def test_build_doctor_lines_is_list_of_strings():
    lines = cli.build_doctor_lines()
    assert lines and all(isinstance(line, str) for line in lines)
    assert any("Excel" in line for line in lines)


def test_doctor_reports_missing_modules(monkeypatch, capsys):
    monkeypatch.setattr(cli.importers, "HAS_OPENPYXL", False)
    monkeypatch.setattr(cli.importers, "HAS_PDFPLUMBER", False)
    monkeypatch.setattr(cli.importers, "HAS_PYPDFIUM2", False)
    monkeypatch.setattr(cli.importers, "HAS_TESSEROCR", False)
    monkeypatch.setattr(cli.importers, "ocr_tessdata_dir", lambda: None)
    monkeypatch.setattr(cli.importers, "ocr_available", lambda: False)
    assert cli.main(["doctor"]) == 0
    out = capsys.readouterr().out
    assert "openpyxl — нет" in out
    assert "pdfplumber — нет" in out
    assert "pypdfium2 — нет" in out
    assert "tesserocr — нет" in out
    assert "Данные Tesseract: не найдены" in out
    assert "OCR: недоступен" in out


def test_pkg_status_variants():
    assert cli._pkg_status("нет-такого-пакета-xyz", False) == (
        "нет-такого-пакета-xyz — нет"
    )
    assert cli._pkg_status("нет-такого-пакета-xyz", True) == (
        "нет-такого-пакета-xyz — есть"
    )


# --- вывод в консоли: denar._console.setup_console --------------------------


class _FakeStream:
    """Поток-заглушка: запоминает вызовы ``reconfigure`` или «падает»."""

    def __init__(self, *, broken: bool = False) -> None:
        self.calls: list[dict[str, str]] = []
        self.broken = broken

    def reconfigure(self, **kwargs: str) -> None:
        if self.broken:
            raise ValueError("stream is closed")
        self.calls.append(kwargs)


def test_setup_console_reconfigures_stdout_and_stderr(monkeypatch):
    out, err = _FakeStream(), _FakeStream()
    monkeypatch.setattr(_console.sys, "platform", "linux")
    monkeypatch.setattr(_console.sys, "stdout", out)
    monkeypatch.setattr(_console.sys, "stderr", err)
    _console.setup_console()
    assert out.calls == [{"encoding": "utf-8", "errors": "replace"}]
    assert err.calls == [{"encoding": "utf-8", "errors": "replace"}]


def test_setup_console_skips_streams_without_reconfigure(monkeypatch):
    monkeypatch.setattr(_console.sys, "platform", "linux")
    monkeypatch.setattr(_console.sys, "stdout", object())
    monkeypatch.setattr(_console.sys, "stderr", object())
    _console.setup_console()  # не падает


def test_setup_console_ignores_reconfigure_errors(monkeypatch):
    out, err = _FakeStream(broken=True), _FakeStream(broken=True)
    monkeypatch.setattr(_console.sys, "platform", "linux")
    monkeypatch.setattr(_console.sys, "stdout", out)
    monkeypatch.setattr(_console.sys, "stderr", err)
    _console.setup_console()
    assert out.calls == [] and err.calls == []


def test_setup_console_windows_branch_never_raises(monkeypatch):
    out, err = _FakeStream(), _FakeStream()
    monkeypatch.setattr(_console.sys, "platform", "win32")
    monkeypatch.setattr(_console.sys, "stdout", out)
    monkeypatch.setattr(_console.sys, "stderr", err)
    _console.setup_console()  # на Windows дёргает kernel32, на Linux — тихо пропускает
    assert out.calls == [{"encoding": "utf-8", "errors": "replace"}]


# --- denar report / denar compare -------------------------------------------


def test_report_subcommand_matches_module_cli(capsys):
    expected_code = report_main([str(BORSCHT)])
    expected_out = capsys.readouterr().out
    code = cli.main(["report", str(BORSCHT)])
    out = capsys.readouterr().out
    assert code == expected_code == 0
    assert out == expected_out
    assert "112,88" in out


def test_report_subcommand_help_uses_denar_prog(capsys):
    with pytest.raises(SystemExit) as excinfo:
        cli.main(["report", "--help"])
    assert excinfo.value.code == 0
    assert "denar report" in capsys.readouterr().out


def test_report_subcommand_error_code(capsys):
    code = cli.main(["report", str(ROOT / "нет-такого.den")])
    captured = capsys.readouterr()
    assert code == 1
    assert captured.err.startswith("Ошибка:")


def test_compare_subcommand_matches_report_compare(capsys):
    expected_code = report_main([str(BORSCHT), "--compare", "market", "market2"])
    expected_out = capsys.readouterr().out
    code = cli.main(["compare", str(BORSCHT), "market", "market2"])
    out = capsys.readouterr().out
    assert code == expected_code == 0
    assert out == expected_out
    assert "113,18" in out
    assert "flour" in out


def test_compare_subcommand_excel_output(capsys, tmp_path):
    pytest.importorskip("openpyxl")
    excel = tmp_path / "diff.xlsx"
    code = cli.main(
        ["compare", str(BORSCHT), "market", "market2", "--excel", str(excel)]
    )
    out = capsys.readouterr().out
    assert code == 0
    assert excel.is_file()
    assert "Excel-отчёт записан" in out


def test_compare_subcommand_help(capsys):
    with pytest.raises(SystemExit) as excinfo:
        cli.main(["compare", "--help"])
    assert excinfo.value.code == 0
    assert "denar compare" in capsys.readouterr().out


# --- denar check ------------------------------------------------------------


def test_check_subcommand_ok(capsys):
    code = cli.main(["check", str(BORSCHT)])
    out = capsys.readouterr().out
    assert code == 0
    assert "Проверка:" in out and "(блюдо borscht)" in out
    assert "[OK] borscht <= 130,00" in out
    assert "Себестоимость порции: 112,88" in out
    assert "Проверок: 1, пройдено: 1, провалено: 0" in out


def test_check_subcommand_fail(capsys, tmp_path):
    path = tmp_path / "bad.den"
    path.write_text(FAIL_CHECK_DEN, encoding="utf-8")
    code = cli.main(["check", str(path)])
    out = capsys.readouterr().out
    assert code == 1
    assert "[FAIL] dish <= 1,00" in out
    assert "дешевле рубля" in out
    assert "факт: 2,30" in out
    assert "Проверок: 1, пройдено: 0, провалено: 1" in out


def test_check_subcommand_no_checks(capsys, tmp_path):
    path = tmp_path / "plain.den"
    path.write_text(NO_CHECK_DEN, encoding="utf-8")
    code = cli.main(["check", str(path)])
    out = capsys.readouterr().out
    assert code == 0
    assert "Условий check в файле нет" in out
    assert "Себестоимость порции: 2,30" in out


def test_check_subcommand_source_option(capsys):
    code = cli.main(["check", str(BORSCHT), "--source", "market2"])
    out = capsys.readouterr().out
    assert code == 0
    assert "Источник: market2" in out
    assert "113,18" in out


def test_check_subcommand_unknown_source(capsys):
    code = cli.main(["check", str(BORSCHT), "--source", "nope"])
    err = capsys.readouterr().err
    assert code == 1
    assert "source 'nope' не объявлен" in err


def test_check_subcommand_syntax_error(capsys, tmp_path):
    bad = tmp_path / "broken.den"
    bad.write_text("price\n", encoding="utf-8")
    code = cli.main(["check", str(bad)])
    err = capsys.readouterr().err
    assert code == 1
    assert err.startswith("Ошибка:")
    assert "Строка 1" in err


def test_check_subcommand_missing_file(capsys, tmp_path):
    code = cli.main(["check", str(tmp_path / "нет.den")])
    err = capsys.readouterr().err
    assert code == 1
    assert err.startswith("Ошибка:")


def test_check_subcommand_help(capsys):
    with pytest.raises(SystemExit) as excinfo:
        cli.main(["check", "--help"])
    assert excinfo.value.code == 0
    assert "denar check" in capsys.readouterr().out


# --- denar import и мастер импорта ------------------------------------------


def test_import_subcommand_without_args_runs_wizard(monkeypatch):
    seen: list[str] = []
    monkeypatch.setattr(
        cli, "run_import_wizard", lambda *a, **k: seen.append("wizard") or 5
    )
    assert cli.main(["import"]) == 5
    assert seen == ["wizard"]


def test_import_subcommand_delegates_to_module(monkeypatch):
    seen: list[list[str]] = []

    def fake(argv: list[str], *, prog: str | None = None) -> int:
        seen.append(list(argv))
        return 3

    monkeypatch.setattr(cli, "_import_main", fake)
    code = cli.main(["import", "прайс.xlsx", "--source", "s", "--out", "s.den"])
    assert code == 3
    assert seen == [["прайс.xlsx", "--source", "s", "--out", "s.den"]]


def test_import_subcommand_help_uses_denar_prog(capsys):
    with pytest.raises(SystemExit) as excinfo:
        cli.main(["import", "--help"])
    assert excinfo.value.code == 0
    assert "denar import" in capsys.readouterr().out


@pytest.mark.skipif(not HAS_OPENPYXL, reason="нужен openpyxl для .xlsx")
def test_import_subcommand_creates_draft(capsys, tmp_path):
    out = tmp_path / "market3.den"
    code = cli.main(
        [
            "import",
            str(EXAMPLES / "sample_price.xlsx"),
            "--source",
            "market3",
            "--out",
            str(out),
            "--skip-rows",
            "1",
        ]
    )
    stdout = capsys.readouterr().out
    assert code == 0
    assert "Импортировано: 2" in stdout
    text = out.read_text(encoding="utf-8")
    assert "price muka_v_s" in text and "price sol" in text
    assert "from market3" in text


@pytest.mark.skipif(not HAS_OPENPYXL, reason="нужен openpyxl для .xlsx")
def test_wizard_imports_xlsx_with_defaults(capsys, tmp_path):
    price = tmp_path / "price.xlsx"
    price.write_bytes((EXAMPLES / "sample_price.xlsx").read_bytes())
    lines, say = _collector()
    prompts: list[str] = []
    answer = _answers([f'"{price}"', "market9", "", ""])

    def ask(prompt: str) -> str:
        prompts.append(prompt)
        return answer(prompt)

    code = cli.run_import_wizard(ask, say)
    stdout = capsys.readouterr().out
    assert code == 0
    out = tmp_path / "price.den"
    assert out.is_file()
    assert str(out) in prompts[2]  # путь по умолчанию — рядом с прайсом
    assert "Сколько первых строк пропустить" in prompts[3]
    text = out.read_text(encoding="utf-8")
    assert "from market9" in text
    assert "muka_v_s" in text and "sol" in text
    assert "Импортировано: 2" in stdout
    assert any("Мастер импорта прайса" in line for line in lines)


def test_wizard_missing_file(capsys, tmp_path):
    lines, say = _collector()
    code = cli.run_import_wizard(_answers([str(tmp_path / "нет.xlsx")]), say)
    err = capsys.readouterr().err
    assert code == 1
    assert "файл не найден" in err


def test_wizard_bad_source_and_skip_rows_reprompt(monkeypatch, tmp_path):
    price = tmp_path / "price.xlsx"
    price.write_bytes(b"x")
    calls: list[list[str]] = []

    def fake(argv: list[str], *, prog: str | None = None) -> int:
        calls.append(list(argv))
        return 0

    monkeypatch.setattr(cli, "_import_main", fake)
    lines, say = _collector()
    answer = _answers([str(price), "плохой id", "1bad", "market9", "", "abc", "2"])
    assert cli.run_import_wizard(answer, say) == 0
    assert any("недопустимое имя источника 'плохой id'" in line for line in lines)
    assert any("недопустимое имя источника '1bad'" in line for line in lines)
    assert any("нужно целое число" in line for line in lines)
    assert calls == [
        [
            str(price),
            "--source",
            "market9",
            "--out",
            str(tmp_path / "price.den"),
            "--skip-rows",
            "2",
        ]
    ]


def test_wizard_negative_skip_rows_reprompts(monkeypatch, tmp_path):
    price = tmp_path / "price.xlsx"
    price.write_bytes(b"x")
    calls: list[list[str]] = []

    def fake(argv: list[str], *, prog: str | None = None) -> int:
        calls.append(list(argv))
        return 0

    monkeypatch.setattr(cli, "_import_main", fake)
    lines, say = _collector()
    answer = _answers([str(price), "s", "", "-1", "0"])
    assert cli.run_import_wizard(answer, say) == 0
    assert any("не может быть отрицательным" in line for line in lines)
    assert calls[0][-2:] == ["--skip-rows", "0"]


def test_wizard_cancel_on_eof():
    lines, say = _collector()

    def ask(prompt: str) -> str:
        raise EOFError

    assert cli.run_import_wizard(ask, say) == 0
    assert lines[-1] == "Отмена."


def test_wizard_pdf_ocr_question(monkeypatch, tmp_path):
    calls: list[list[str]] = []

    def fake(argv: list[str], *, prog: str | None = None) -> int:
        calls.append(list(argv))
        return 0

    monkeypatch.setattr(cli, "_import_main", fake)
    pdf = tmp_path / "scan.pdf"
    pdf.write_bytes(b"%PDF-1.4")
    lines, say = _collector()
    default_out = str(tmp_path / "scan.den")

    assert cli.run_import_wizard(_answers([str(pdf), "market5", "", "", "y"]), say) == 0
    assert calls[0][:5] == [str(pdf), "--source", "market5", "--out", default_out]
    assert "--ocr" in calls[0]

    assert cli.run_import_wizard(_answers([str(pdf), "market5", "", "", "n"]), say) == 0
    assert "--ocr" not in calls[1]

    assert cli.run_import_wizard(_answers([str(pdf), "market5", "", "", "да"]), say) == 0
    assert "--ocr" in calls[2]

    txt = tmp_path / "price.csv"
    txt.write_text("a;b\n", encoding="utf-8")
    assert cli.run_import_wizard(_answers([str(txt), "s", "", "", "y"]), say) == 0
    assert "--ocr" not in calls[3]
    assert all("PDF — скан" not in line for line in lines)


def test_wizard_empty_file_answer_treated_as_missing(capsys):
    lines, say = _collector()
    code = cli.run_import_wizard(_answers(["   "]), say)
    err = capsys.readouterr().err
    assert code == 1
    assert "файл не найден: (пусто)" in err


# --- меню (запуск двойным щелчком) ------------------------------------------


def test_menu_exit_zero():
    lines, say = _collector()
    assert cli.run_menu(_answers(["0"]), say) == 0
    assert lines and "Что сделать?" in lines[0]


def test_menu_empty_answer_means_exit():
    lines, say = _collector()
    assert cli.run_menu(_answers([""]), say) == 0


def test_menu_eof_exits():
    lines, say = _collector()

    def ask(prompt: str) -> str:
        raise EOFError

    assert cli.run_menu(ask, say) == 0


def test_menu_unknown_item_reprompts():
    lines, say = _collector()
    assert cli.run_menu(_answers(["9", "0"]), say) == 0
    assert any("Нет такого пункта: '9'" in line for line in lines)


def test_menu_doctor(monkeypatch):
    monkeypatch.setattr(cli, "build_doctor_lines", lambda: ["D1", "D2"])
    lines, say = _collector()
    assert cli.run_menu(_answers(["5", "0"]), say) == 0
    assert "D1\nD2" in lines


def test_menu_import_calls_wizard(monkeypatch):
    calls: list[str] = []
    monkeypatch.setattr(
        cli, "run_import_wizard", lambda *a, **k: calls.append("w") or 0
    )
    lines, say = _collector()
    assert cli.run_menu(_answers(["1", "0"]), say) == 0
    assert calls == ["w"]


def test_menu_report(monkeypatch):
    seen: list[list[str]] = []

    def fake(argv: list[str], *, prog: str | None = None) -> int:
        seen.append(list(argv))
        return 0

    monkeypatch.setattr(cli, "_report_main", fake)
    lines, say = _collector()
    assert cli.run_menu(_answers(["2", str(BORSCHT), "", "0"]), say) == 0
    assert seen == [[str(BORSCHT)]]
    assert cli.run_menu(_answers(["2", f'"{BORSCHT}"', "report.xlsx", "0"]), say) == 0
    assert seen[1] == [str(BORSCHT), "--excel", "report.xlsx"]


def test_menu_report_missing_file():
    lines, say = _collector()
    assert cli.run_menu(_answers(["2", "нет-такого.den", "0"]), say) == 0
    assert any("Файл не найден: нет-такого.den" in line for line in lines)
    assert any(line == "Отмена." for line in lines)


def test_menu_compare(monkeypatch):
    seen: list[list[str]] = []

    def fake(argv: list[str], *, prog: str | None = None) -> int:
        seen.append(list(argv))
        return 0

    monkeypatch.setattr(cli, "_report_main", fake)
    lines, say = _collector()
    assert (
        cli.run_menu(_answers(["3", str(BORSCHT), "market", "market2", "0"]), say) == 0
    )
    assert seen == [[str(BORSCHT), "--compare", "market", "market2"]]


def test_menu_check(monkeypatch):
    seen: list[list[str]] = []

    def fake(argv: list[str]) -> int:
        seen.append(list(argv))
        return 0

    monkeypatch.setattr(cli, "_cmd_check", fake)
    lines, say = _collector()
    assert cli.run_menu(_answers(["4", str(BORSCHT), "market2", "0"]), say) == 0
    assert seen == [[str(BORSCHT), "--source", "market2"]]
    assert cli.run_menu(_answers(["4", str(BORSCHT), "", "0"]), say) == 0
    assert seen[1] == [str(BORSCHT)]
