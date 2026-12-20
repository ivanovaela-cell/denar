"""Тесты отчётов и CLI (шаг 6): format_text_report, write_excel_report, main."""

from pathlib import Path

import pytest

from denar import report
from denar.evaluator import evaluate
from denar.money import Money
from denar.parser import parse, parse_file
from denar.report import (
    DEFAULT_SOURCE_LABEL,
    HAS_OPENPYXL,
    format_text_report,
    main,
    write_excel_report,
)

BORSCHT = Path(__file__).resolve().parents[1] / "examples" / "borscht.den"

BORSCHT_ITEMS = [
    "beef",
    "potato",
    "beetroot",
    "cabbage",
    "carrot",
    "onion",
    "tomato_paste",
    "oil",
    "salt",
    "water",
    "flour",
]


@pytest.fixture(scope="module")
def borscht():
    return parse_file(BORSCHT)


def position_lines(text: str) -> list[str]:
    """Строки блока «Позиции:» (между заголовком и разделителем ``-----``)."""
    lines = text.splitlines()
    start = lines.index("Позиции:") + 1
    end = lines.index("-----", start)
    return lines[start:end]


def trace_lines(text: str) -> list[str]:
    """Строки блока «Trace:» без ведущих пробелов."""
    lines = text.splitlines()
    start = lines.index("Trace:") + 1
    return [line.strip() for line in lines[start:] if line.strip()]


def build_program(*extra: str, a_price: str = "10,00", b_price: str = "3,00"):
    """a (1 kg), b (0,5 kg), yield 4 portion; ``extra`` — директивы после rule."""
    lines = [
        'source s "Магазин" date "2026-01-01"',
        f"price a {a_price} per kg from s",
        f"price b {b_price} per kg from s",
        "yield d 4 portion",
        "norm d a 1 kg per portion",
        "norm d b 0,5 kg per portion",
        "rule d = sum(a, b)",
        *extra,
    ]
    return parse("\n".join(lines) + "\n")


class TestTextReport:
    def test_market_contains_totals_and_all_items(self, borscht):
        text = format_text_report(evaluate(borscht, source="market"))
        assert text.startswith("=== Себестоимость: borscht ===\n")
        assert "Источник: market\n" in text
        assert "Выход: 10 portion\n" in text
        assert "112,88" in text
        assert "1128,80" in text
        rows = position_lines(text)
        assert [row.split()[0] for row in rows] == BORSCHT_ITEMS
        assert all(row.endswith("(market)") for row in rows)

    def test_market_structure(self, borscht):
        text = format_text_report(evaluate(borscht, source="market"))
        lines = text.splitlines()
        assert "Итого на порцию: 112,88" in lines
        assert "round: 2 знака (half-up)" in lines
        assert "Партия (10 portion): 1128,80" in lines
        assert (
            '  [OK] borscht <= 130,00 — "Себестоимость порции борща не должна'
            ' превышать 130 руб"'
        ) in lines
        assert "       факт: 112,88" in lines
        assert text.endswith("\n")
        assert all(line == line.rstrip() for line in lines)

    def test_market_trace_section(self, borscht):
        text = format_text_report(evaluate(borscht, source="market"))
        steps = trace_lines(text)
        assert steps[0] == (
            "1. beef: 520,00 per kg × 0,150 kg = 78,00 (source: market)"
        )
        assert steps[11] == "12. итог: 112,88"
        assert steps[12] == "13. round 2: 112,88"
        assert steps[13] == "14. check <= 130,00: OK"
        assert steps[14] == "15. партия: 112,88 × 10 = 1128,80"
        assert len(steps) == 15

    def test_market2_report(self, borscht):
        text = format_text_report(evaluate(borscht, source="market2"))
        assert "Источник: market2\n" in text
        assert "Итого на порцию: 113,18" in text
        assert "Партия (10 portion): 1131,80" in text
        rows = position_lines(text)
        flour_row = rows[-1]
        assert flour_row.split()[0] == "flour"
        assert "52,00 per kg × 0,050 kg = 2,60" in flour_row
        assert flour_row.endswith("(market2)")
        assert all(row.endswith("(market2)") for row in rows)
        steps = trace_lines(text)
        assert "13. round 2: 113,18" in steps
        assert "15. партия: 113,18 × 10 = 1131,80" in steps

    def test_default_source_label(self, borscht):
        text = format_text_report(evaluate(borscht))
        assert f"Источник: {DEFAULT_SOURCE_LABEL}\n" in text
        assert "первая объявленная цена" in text
        assert "112,88" in text
        rows = position_lines(text)
        assert all(row.endswith("(market)") for row in rows)

    def test_without_round_and_checks(self):
        text = format_text_report(evaluate(build_program()))
        lines = text.splitlines()
        assert not any(line.startswith("round:") for line in lines)
        assert "Итого на порцию: 11,50" in lines
        assert "Партия (4 portion): 46,00" in lines
        assert "  (нет проверок)" in lines
        steps = trace_lines(text)
        assert len(steps) == 4
        assert steps[-2] == "3. итог: 11,50"
        assert steps[-1] == "4. партия: 11,50 × 4 = 46,00"

    def test_round_zero_label(self):
        # 10,00 + 3,00 × 0,5 = 11,50 -> round 0 -> 12,00
        text = format_text_report(evaluate(build_program("round d 0")))
        assert "round: 0 знаков (half-up)" in text
        assert "Итого на порцию: 12,00" in text
        assert "Партия (4 portion): 48,00" in text
        steps = trace_lines(text)
        assert steps[-3] == "3. итог: 12,00"
        assert steps[-2] == "4. round 0: 12,00"
        assert steps[-1] == "5. партия: 12,00 × 4 = 48,00"

    def test_round_one_label(self):
        # 10,00 + 3,33 × 0,5 = 10,00 + 1,67 = 11,67 -> round 1 -> 11,70
        text = format_text_report(
            evaluate(build_program("round d 1", b_price="3,33"))
        )
        assert "round: 1 знак (half-up)" in text
        assert "Итого на порцию: 11,70" in text


class TestCli:
    def test_cli_market2(self, capsys):
        code = main([str(BORSCHT), "--source", "market2"])
        captured = capsys.readouterr()
        assert code == 0
        assert "Источник: market2" in captured.out
        assert "Итого на порцию: 113,18" in captured.out
        assert "Партия (10 portion): 1131,80" in captured.out
        assert captured.err == ""

    def test_cli_default_source(self, capsys):
        code = main([str(BORSCHT)])
        captured = capsys.readouterr()
        assert code == 0
        assert DEFAULT_SOURCE_LABEL in captured.out
        assert "112,88" in captured.out
        assert captured.err == ""

    def test_cli_dish(self, capsys):
        code = main([str(BORSCHT), "--dish", "borscht", "--source", "market"])
        captured = capsys.readouterr()
        assert code == 0
        assert "=== Себестоимость: borscht ===" in captured.out

    def test_cli_syntax_error(self, tmp_path, capsys):
        bad = tmp_path / "bad.den"
        bad.write_text(
            'source s "S"\nprice a 10,00 per kg from nope\n', encoding="utf-8"
        )
        code = main([str(bad)])
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert captured.err.startswith("Ошибка: ")
        assert "Строка 2" in captured.err

    def test_cli_eval_error(self, capsys):
        code = main([str(BORSCHT), "--source", "нет_такого"])
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert "нет_такого" in captured.err

    def test_cli_missing_file(self, tmp_path, capsys):
        code = main([str(tmp_path / "nope.den")])
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert captured.err.startswith("Ошибка: ")

    def test_cli_excel(self, tmp_path, capsys):
        pytest.importorskip("openpyxl")
        out_path = tmp_path / "borscht.xlsx"
        code = main(
            [str(BORSCHT), "--source", "market2", "--excel", str(out_path)]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert "113,18" in captured.out
        assert "Excel-отчёт записан" in captured.out
        assert out_path.exists()


class TestExcel:
    def test_writer_emits_float_numbers(self):
        # writer кладёт в ячейки float рублей (не строки и не копейки)
        value = report._money_float(Money(52000))
        assert isinstance(value, float)
        assert value == 520.0
        assert report._money_float(Money(11288)) == 112.88
        assert report._money_float(Money(112880)) == 1128.8

    def test_excel_without_openpyxl(self, tmp_path, borscht, monkeypatch):
        monkeypatch.setattr(report, "openpyxl", None)
        monkeypatch.setattr(report, "HAS_OPENPYXL", False)
        path = tmp_path / "out.xlsx"
        with pytest.raises(RuntimeError) as excinfo:
            write_excel_report(evaluate(borscht, source="market"), path)
        assert "pip install openpyxl" in str(excinfo.value)
        assert not path.exists()

    def test_excel_market(self, tmp_path, borscht):
        openpyxl = pytest.importorskip("openpyxl")
        assert HAS_OPENPYXL is True
        path = tmp_path / "borscht.xlsx"
        write_excel_report(evaluate(borscht, source="market"), str(path))
        assert path.exists()
        workbook = openpyxl.load_workbook(str(path))
        assert workbook.sheetnames == ["cost", "trace", "checks"]

        cost = workbook["cost"]
        header = [cell.value for cell in cost[1]]
        assert header == [
            "item",
            "price",
            "unit",
            "norm",
            "unit",
            "cost",
            "source",
        ]
        rows = list(cost.iter_rows(min_row=2, max_row=12, values_only=True))
        assert [row[0] for row in rows] == BORSCHT_ITEMS
        beef = rows[0]
        # целые float openpyxl при чтении отдаёт как int — проверяем «число, не строка»
        assert beef[1] == 520.0 and isinstance(beef[1], (int, float))
        assert not isinstance(beef[1], bool)
        assert beef[2] == "kg"
        assert beef[3] == 0.15 and isinstance(beef[3], (int, float))
        assert beef[4] == "kg"
        assert beef[5] == 78.0 and isinstance(beef[5], (int, float))
        assert beef[6] == "market"
        assert rows[-1][0] == "flour"
        assert rows[-1][5] == 2.3
        assert cost.cell(row=2, column=2).number_format == "0.00"
        assert cost.cell(row=2, column=6).number_format == "0.00"

        total_row = next(
            row
            for row in cost.iter_rows(min_row=13)
            if row[0].value == "Итого на порцию"
        )
        assert total_row[1].value == 112.88
        assert isinstance(total_row[1].value, float)
        assert total_row[1].number_format == "0.00"
        summary = {
            row[0].value: row[1].value
            for row in cost.iter_rows(min_row=13)
            if row[0].value is not None
        }
        assert summary == {
            "Итого на порцию": 112.88,
            "Партия": 1128.8,
            "round": 2,
        }

        trace = workbook["trace"]
        trace_values = [row[0] for row in trace.iter_rows(values_only=True)]
        assert trace_values == evaluate(borscht, source="market").trace
        assert trace_values[0] == (
            "beef: 520,00 per kg × 0,150 kg = 78,00 (source: market)"
        )
        assert trace_values[-1] == "Партия: 112,88 × 10 portion = 1128,80"

        checks = workbook["checks"]
        check_rows = list(checks.iter_rows(values_only=True))
        assert check_rows[0] == (
            "dish",
            "op",
            "expected",
            "actual",
            "ok",
            "message",
        )
        assert len(check_rows) == 2
        dish, op, expected, actual, ok, message = check_rows[1]
        assert dish == "borscht"
        assert op == "<="
        assert expected == 130.0 and isinstance(expected, (int, float))
        assert actual == 112.88
        assert ok is True
        assert message == "Себестоимость порции борща не должна превышать 130 руб"
        assert checks.cell(row=2, column=3).number_format == "0.00"
        assert checks.cell(row=2, column=4).number_format == "0.00"

    def test_excel_market2(self, tmp_path, borscht):
        openpyxl = pytest.importorskip("openpyxl")
        path = tmp_path / "borscht2.xlsx"
        write_excel_report(evaluate(borscht, source="market2"), path)
        cost = openpyxl.load_workbook(str(path))["cost"]
        summary = {
            row[0].value: row[1].value
            for row in cost.iter_rows(min_row=13)
            if row[0].value is not None
        }
        assert summary["Итого на порцию"] == 113.18
        assert summary["Партия"] == 1131.8
        flour = list(
            cost.iter_rows(min_row=2, max_row=12, values_only=True)
        )[-1]
        assert flour[0] == "flour"
        assert flour[1] == 52.0
        assert flour[5] == 2.6
        assert flour[6] == "market2"

    def test_excel_without_round_and_checks(self, tmp_path):
        openpyxl = pytest.importorskip("openpyxl")
        path = tmp_path / "d.xlsx"
        write_excel_report(evaluate(build_program()), str(path))
        workbook = openpyxl.load_workbook(str(path))
        cost = workbook["cost"]
        summary = {
            row[0].value: row[1].value
            for row in cost.iter_rows(min_row=2)
            if row[0].value in ("Итого на порцию", "Партия", "round")
        }
        assert summary == {"Итого на порцию": 11.5, "Партия": 46.0}
        assert workbook["checks"].max_row == 1
        assert workbook["trace"].max_row == 4