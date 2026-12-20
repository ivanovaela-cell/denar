"""Тесты сравнения источников (шаг 7): compare_sources, отчёт diff, CLI --compare."""

from decimal import Decimal
from pathlib import Path

import pytest

from denar import report
from denar.compare import DiffResult, ItemDiff, compare_sources
from denar.money import DenarTypeError, Money
from denar.parser import parse, parse_file
from denar.provenance import DenarEvalError, DenarSourceError
from denar.report import (
    format_compare_report,
    main,
    write_excel_compare_report,
)
from denar.units import Qty, Rate, Unit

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


def compare_program(price_a="10,00", price_b="12,00", *extra):
    """Два источника s1/s2, item a (1 kg), yield 1 portion; ``extra`` — после rule."""
    lines = [
        'source s1 "Рынок" date "2026-01-01"',
        'source s2 "Опт" date "2026-01-02"',
        f"price a {price_a} per kg from s1",
        f"price a {price_b} per kg from s2",
        "yield d 1 portion",
        "norm d a 1 kg per portion",
        "rule d = sum(a)",
        *extra,
    ]
    return parse("\n".join(lines) + "\n")


def missing_price_program():
    """У item b цена только в s1: оценка s2 — DenarSourceError."""
    lines = [
        'source s1 "Рынок" date "2026-01-01"',
        'source s2 "Опт" date "2026-01-02"',
        "price a 10,00 per kg from s1",
        "price a 12,00 per kg from s2",
        "price b 3,00 per kg from s1",
        "yield d 1 portion",
        "norm d a 1 kg per portion",
        "norm d b 0,5 kg per portion",
        "rule d = sum(a, b)",
    ]
    return parse("\n".join(lines) + "\n")


def position_lines(text):
    """Строки блока «Позиции:» (между заголовком и разделителем ``-----``)."""
    lines = text.splitlines()
    start = lines.index("Позиции:") + 1
    end = lines.index("-----", start)
    return lines[start:end]


class TestCompareSources:
    def test_borscht_market_vs_market2(self, borscht):
        diff = compare_sources(borscht, "market", "market2")
        assert isinstance(diff, DiffResult)
        assert diff.dish == "borscht"
        assert diff.source_a == "market"
        assert diff.source_b == "market2"
        assert [item.item for item in diff.items] == BORSCHT_ITEMS
        assert diff.changed_count == 1
        assert diff.unchanged_count == 10
        assert [item.item for item in diff.items if item.changed] == ["flour"]

        beef = diff.items[0]
        assert isinstance(beef, ItemDiff)
        assert beef.price_a == Rate(Money(52000), Unit.KG)
        assert beef.price_b == Rate(Money(52000), Unit.KG)
        assert beef.delta_price == Money(0)
        assert beef.cost_a == Money(7800)
        assert beef.cost_b == Money(7800)
        assert beef.delta_cost == Money(0)
        assert beef.changed is False

        flour = diff.items[-1]
        assert flour.item == "flour"
        assert flour.price_a == Rate(Money(4590), Unit.KG)
        assert flour.price_b == Rate(Money(5200), Unit.KG)
        assert flour.delta_price == Money(610)
        assert flour.cost_a == Money(230)
        assert flour.cost_b == Money(260)
        assert flour.delta_cost == Money(30)
        assert flour.changed is True

        assert diff.total_a == Money(11288)
        assert diff.total_b == Money(11318)
        assert diff.delta_total_per_portion == Money(30)
        assert diff.batch_a == Money(112880)
        assert diff.batch_b == Money(113180)
        assert diff.delta_total_batch == Money(300)
        assert diff.yield_qty == Qty(Decimal("10"), Unit.PORTION)

        assert len(diff.checks_a) == 1
        assert len(diff.checks_b) == 1
        assert diff.checks_a[0].ok is True
        assert diff.checks_b[0].ok is True
        assert diff.checks_a[0].actual == Money(11288)
        assert diff.checks_b[0].actual == Money(11318)
        assert diff.checks_a[0].expected == Money(13000)
        assert diff.checks_b[0].expected == Money(13000)

    def test_delta_sign_negative_when_reversed(self, borscht):
        diff = compare_sources(borscht, "market2", "market")
        flour = diff.items[-1]
        assert flour.delta_price == Money(-610)
        assert flour.delta_cost == Money(-30)
        assert flour.changed is True
        assert diff.changed_count == 1
        assert diff.total_a == Money(11318)
        assert diff.total_b == Money(11288)
        assert diff.delta_total_per_portion == Money(-30)
        assert diff.delta_total_batch == Money(-300)
        text = format_compare_report(diff)
        lines = text.splitlines()
        assert "Δ -6,10" in position_lines(text)[-1]
        assert "Δ -0,30" in position_lines(text)[-1]
        total_line = next(
            line for line in lines if line.startswith("Итого на порцию:")
        )
        assert "Δ -0,30" in total_line
        batch_line = next(line for line in lines if line.startswith("Партия ("))
        assert "Δ -3,00" in batch_line

    def test_same_source_raises(self, borscht):
        with pytest.raises(DenarEvalError) as excinfo:
            compare_sources(borscht, "market", "market")
        assert "самим собой" in str(excinfo.value)
        assert "market" in str(excinfo.value)

    def test_unknown_source_raises(self, borscht):
        with pytest.raises(DenarSourceError) as excinfo:
            compare_sources(borscht, "market", "nope")
        assert excinfo.value.source_id == "nope"
        assert excinfo.value.line is None
        assert "nope" in str(excinfo.value)
        with pytest.raises(DenarSourceError) as excinfo_a:
            compare_sources(borscht, "nope", "market")
        assert excinfo_a.value.source_id == "nope"

    def test_missing_price_in_one_source(self):
        program = missing_price_program()
        with pytest.raises(DenarSourceError) as excinfo:
            compare_sources(program, "s1", "s2")
        err = excinfo.value
        assert err.source_id == "s2"
        assert err.item == "b"
        assert err.line == 9
        assert "b" in str(err)

    def test_failed_check_does_not_raise(self):
        # check перестал проходить в B: compare не падает, видно в checks_b
        program = compare_program("10,00", "12,00", 'check d <= 11,00 "лимит"')
        diff = compare_sources(program, "s1", "s2")
        assert diff.total_a == Money(1000)
        assert diff.total_b == Money(1200)
        assert diff.delta_total_per_portion == Money(200)
        assert diff.delta_total_batch == Money(200)
        assert diff.checks_a[0].ok is True
        assert diff.checks_b[0].ok is False
        assert diff.checks_b[0].actual == Money(1200)
        assert diff.checks_b[0].expected == Money(1100)
        assert diff.checks_b[0].message == "лимит"
        lines = format_compare_report(diff).splitlines()
        assert "  s1: [OK] <= 11,00 (факт 10,00)" in lines
        assert '  s2: [FAIL] <= 11,00 (факт 12,00) — "лимит"' in lines

    def test_both_checks_fail_without_raise(self):
        program = compare_program("10,00", "12,00", "check d <= 5,00")
        diff = compare_sources(program, "s1", "s2")
        assert [check.ok for check in diff.checks_a] == [False]
        assert [check.ok for check in diff.checks_b] == [False]
        lines = format_compare_report(diff).splitlines()
        assert "  s1: [FAIL] <= 5,00 (факт 10,00)" in lines
        assert "  s2: [FAIL] <= 5,00 (факт 12,00)" in lines

    def test_type_validation(self, borscht):
        with pytest.raises(DenarTypeError):
            compare_sources("not a program", "market", "market2")
        with pytest.raises(DenarTypeError):
            compare_sources(borscht, 1, "market2")
        with pytest.raises(DenarTypeError):
            compare_sources(borscht, "market", None)
        with pytest.raises(DenarTypeError):
            compare_sources(borscht, "market", "market2", dish=5)


class TestCompareReport:
    def test_borscht_text_report(self, borscht):
        diff = compare_sources(borscht, "market", "market2")
        text = format_compare_report(diff)
        lines = text.splitlines()
        assert lines[0] == "=== Сравнение: borscht ==="
        assert lines[1] == "A: market    B: market2"
        assert lines[2] == "Изменённых позиций: 1 из 11"
        assert lines[3] == ""
        assert lines[4] == "Позиции:"
        rows = position_lines(text)
        assert [row.split()[0] for row in rows] == BORSCHT_ITEMS
        # все строки позиций выровнены по колонкам — одинаковой длины
        assert len({len(row) for row in rows}) == 1
        beef_line, flour_line = rows[0], rows[-1]
        assert "520,00 → 520,00" in beef_line
        assert "Δ  0,00" in beef_line
        assert "cost 78,00 → 78,00" in beef_line
        assert "45,90 →  52,00" in flour_line
        assert "Δ +6,10" in flour_line
        assert "cost  2,30 →  2,60" in flour_line
        assert "Δ +0,30" in flour_line
        separator = lines.index("-----")
        assert (
            lines[separator + 1]
            == "Итого на порцию:   112,88 →  113,18   Δ +0,30"
        )
        assert (
            lines[separator + 2]
            == "Партия (10 portion): 1128,80 → 1131,80   Δ +3,00"
        )
        assert "  market : [OK] <= 130,00 (факт 112,88)" in lines
        assert "  market2: [OK] <= 130,00 (факт 113,18)" in lines
        assert text.endswith("\n")
        assert all(line == line.rstrip() for line in lines)

    def test_no_checks(self):
        diff = compare_sources(compare_program(), "s1", "s2")
        lines = format_compare_report(diff).splitlines()
        assert "Изменённых позиций: 1 из 1" in lines
        assert "Итого на порцию:  10,00 → 12,00   Δ +2,00" in lines
        assert "Партия (1 portion): 10,00 → 12,00   Δ +2,00" in lines
        assert "  (нет проверок)" in lines

    def test_signed_delta(self):
        assert report._signed_delta(Money(0)) == "0,00"
        assert report._signed_delta(Money(610)) == "+6,10"
        assert report._signed_delta(Money(-120)) == "-1,20"


class TestCompareCli:
    def test_cli_compare(self, capsys):
        code = main([str(BORSCHT), "--compare", "market", "market2"])
        captured = capsys.readouterr()
        assert code == 0
        assert "=== Сравнение: borscht ===" in captured.out
        assert "Изменённых позиций: 1 из 11" in captured.out
        assert "Δ +0,30" in captured.out
        assert "Δ +3,00" in captured.out
        assert captured.err == ""

    def test_cli_compare_same_source(self, capsys):
        code = main([str(BORSCHT), "--compare", "market", "market"])
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert captured.err.startswith("Ошибка: ")
        assert "самим собой" in captured.err

    def test_cli_compare_unknown_source(self, capsys):
        code = main([str(BORSCHT), "--compare", "market", "nope"])
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert "nope" in captured.err

    def test_cli_compare_and_source_conflict(self, capsys):
        code = main(
            [
                str(BORSCHT),
                "--compare",
                "market",
                "market2",
                "--source",
                "market",
            ]
        )
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert "--compare" in captured.err
        assert "--source" in captured.err

    def test_cli_compare_excel(self, tmp_path, capsys):
        pytest.importorskip("openpyxl")
        out_path = tmp_path / "diff.xlsx"
        code = main(
            [
                str(BORSCHT),
                "--compare",
                "market",
                "market2",
                "--excel",
                str(out_path),
            ]
        )
        captured = capsys.readouterr()
        assert code == 0
        assert "Сравнение: borscht" in captured.out
        assert "Excel-отчёт записан" in captured.out
        assert out_path.exists()


class TestCompareExcel:
    def test_excel_diff_borscht(self, tmp_path, borscht):
        openpyxl = pytest.importorskip("openpyxl")
        path = tmp_path / "diff.xlsx"
        diff = compare_sources(borscht, "market", "market2")
        write_excel_compare_report(diff, str(path))
        workbook = openpyxl.load_workbook(str(path))
        assert workbook.sheetnames == ["diff", "checks"]

        sheet = workbook["diff"]
        assert [cell.value for cell in sheet[1]] == [
            "item",
            "price_a",
            "price_b",
            "delta_price",
            "cost_a",
            "cost_b",
            "delta_cost",
            "changed",
        ]
        rows = list(sheet.iter_rows(min_row=2, max_row=12, values_only=True))
        assert [row[0] for row in rows] == BORSCHT_ITEMS
        beef = rows[0]
        # целые float openpyxl при чтении отдаёт как int — «число, не строка»
        assert beef[1] == 520.0 and isinstance(beef[1], (int, float))
        assert beef[2] == 520.0
        assert beef[3] == 0 and isinstance(beef[3], (int, float))
        assert beef[4] == 78.0 and beef[5] == 78.0
        assert beef[6] == 0 and isinstance(beef[6], (int, float))
        assert beef[7] is False
        flour = rows[-1]
        assert flour[1] == 45.9
        assert flour[2] == 52.0
        assert flour[3] == 6.1 and isinstance(flour[3], float)
        assert flour[4] == 2.3 and flour[5] == 2.6
        assert flour[6] == 0.3 and isinstance(flour[6], float)
        assert flour[7] is True
        # дельты и деньги — числа с форматом 0.00
        assert sheet.cell(row=12, column=4).number_format == "0.00"
        assert sheet.cell(row=12, column=7).number_format == "0.00"
        assert sheet.cell(row=2, column=4).number_format == "0.00"

        summary = {
            row[0].value: [row[4].value, row[5].value, row[6].value]
            for row in sheet.iter_rows(min_row=13)
            if row[0].value is not None
        }
        assert summary == {
            "Итого на порцию": [112.88, 113.18, 0.3],
            "Партия": [1128.8, 1131.8, 3.0],
        }
        total_row = next(
            row
            for row in sheet.iter_rows(min_row=13)
            if row[0].value == "Итого на порцию"
        )
        delta_cell = total_row[6]
        assert isinstance(delta_cell.value, float)
        assert delta_cell.value == 0.3
        assert delta_cell.number_format == "0.00"

        checks = workbook["checks"]
        check_rows = list(checks.iter_rows(values_only=True))
        assert check_rows[0] == (
            "source",
            "dish",
            "op",
            "expected",
            "actual",
            "ok",
            "message",
        )
        assert len(check_rows) == 3
        assert check_rows[1][0] == "market"
        assert check_rows[1][1] == "borscht"
        assert check_rows[1][2] == "<="
        assert check_rows[1][3] == 130.0
        assert check_rows[1][4] == 112.88
        assert check_rows[1][5] is True
        assert (
            check_rows[1][6]
            == "Себестоимость порции борща не должна превышать 130 руб"
        )
        assert check_rows[2][0] == "market2"
        assert check_rows[2][4] == 113.18
        assert check_rows[2][5] is True
        assert checks.cell(row=2, column=4).number_format == "0.00"
        assert checks.cell(row=2, column=5).number_format == "0.00"

    def test_excel_failed_check_visible(self, tmp_path, borscht):
        openpyxl = pytest.importorskip("openpyxl")
        program = compare_program("10,00", "12,00", 'check d <= 11,00 "лимит"')
        path = tmp_path / "diff_fail.xlsx"
        write_excel_compare_report(
            compare_sources(program, "s1", "s2"), str(path)
        )
        checks = openpyxl.load_workbook(str(path))["checks"]
        rows = list(checks.iter_rows(values_only=True))
        assert rows[1][0] == "s1"
        assert rows[1][5] is True
        assert rows[1][6] == "лимит"
        assert rows[2][0] == "s2"
        assert rows[2][3] == 11.0
        assert rows[2][4] == 12.0
        assert rows[2][5] is False
        assert rows[2][6] == "лимит"

    def test_excel_compare_without_openpyxl(
        self, tmp_path, borscht, monkeypatch
    ):
        monkeypatch.setattr(report, "openpyxl", None)
        monkeypatch.setattr(report, "HAS_OPENPYXL", False)
        path = tmp_path / "diff.xlsx"
        diff = compare_sources(borscht, "market", "market2")
        with pytest.raises(RuntimeError) as excinfo:
            write_excel_compare_report(diff, str(path))
        assert "pip install openpyxl" in str(excinfo.value)
        assert not path.exists()

    def test_cli_compare_without_openpyxl(self, tmp_path, capsys, monkeypatch):
        monkeypatch.setattr(report, "openpyxl", None)
        monkeypatch.setattr(report, "HAS_OPENPYXL", False)
        path = tmp_path / "diff.xlsx"
        code = main(
            [
                str(BORSCHT),
                "--compare",
                "market",
                "market2",
                "--excel",
                str(path),
            ]
        )
        captured = capsys.readouterr()
        assert code == 1
        assert captured.out == ""
        assert "pip install openpyxl" in captured.err




