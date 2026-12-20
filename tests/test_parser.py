"""Тесты парсера .den (шаг 4)."""

from decimal import Decimal
from pathlib import Path

import pytest

from denar.money import Money
from denar.parser import (
    CHECK_OPS,
    Alias,
    Check,
    DenarSyntaxError,
    Norm,
    Price,
    Program,
    Round,
    Rule,
    Source,
    Yield,
    parse,
    parse_file,
)
from denar.units import Qty, Unit

BORSCHT = Path(__file__).resolve().parents[1] / "examples" / "borscht.den"


def error_of(text: str) -> DenarSyntaxError:
    with pytest.raises(DenarSyntaxError) as excinfo:
        parse(text)
    return excinfo.value


class TestCommentsAndBlankLines:
    def test_comments_and_blank_lines_ignored(self):
        text = (
            "# только комментарий\n"
            "\n"
            "   \n"
            'source s "Название # не комментарий"\n'
            "price a 5.00 per kg from s   # цена\n"
        )
        program = parse(text)
        assert len(program.sources) == 1
        assert program.sources[0].title == "Название # не комментарий"
        assert program.sources[0].line == 4
        assert len(program.prices) == 1
        assert program.prices[0].line == 5
        assert program.prices[0].money == Money(500)

    def test_empty_text_gives_empty_program(self):
        program = parse("\n# пусто\n   \n")
        assert isinstance(program, Program)
        assert program.statements == ()
        assert program.sources == ()
        assert program.prices == ()
        assert program.items == ()
        assert program.dishes == ()

    def test_each_statement_kind_parses(self):
        text = (
            'source s "Магазин" date "2026-01-01"\n'
            "price a 1,00 per kg from s\n"
            "yield d 1 portion\n"
            "norm d a 1 kg per portion\n"
            "rule d = sum(a)\n"
            "round d 0\n"
            'check d <= 5,00 "проверка"\n'
        )
        program = parse(text)
        assert isinstance(program.sources[0], Source)
        assert isinstance(program.prices[0], Price)
        assert isinstance(program.yields[0], Yield)
        assert isinstance(program.norms[0], Norm)
        assert isinstance(program.rules[0], Rule)
        assert isinstance(program.rounds[0], Round)
        assert isinstance(program.checks[0], Check)
        assert len(program.statements) == 7
        assert [type(s) for s in program.statements] == [
            Source,
            Price,
            Yield,
            Norm,
            Rule,
            Round,
            Check,
        ]
        assert program.items == ("a",)
        assert program.dishes == ("d",)

    def test_source_without_date(self):
        program = parse('source s "Без даты"\n')
        assert program.sources[0] == Source(id="s", title="Без даты", date=None, line=1)

    def test_sum_without_spaces(self):
        text = (
            'source s "S"\n'
            "price a 1,00 per kg from s\n"
            "price b 2,00 per kg from s\n"
            "rule d = sum(a,b)\n"
        )
        program = parse(text)
        assert program.rules[0].items == ("a", "b")


class TestDecimalSeparator:
    def test_comma_and_dot_same_money(self):
        comma = parse('source s "S"\nprice a 100,55 per kg from s\n')
        dot = parse('source s "S"\nprice a 100.55 per kg from s\n')
        assert comma.prices[0].money == dot.prices[0].money == Money(10055)
        assert comma.prices[0] == Price(
            item="a", money=Money(10055), unit=Unit.KG, source="s", line=2
        )

    def test_comma_and_dot_same_qty(self):
        template = (
            'source s "S"\n'
            "price a 1,00 per kg from s\n"
            "norm d a {qty} kg per portion\n"
        )
        comma = parse(template.format(qty="0,150"))
        dot = parse(template.format(qty="0.150"))
        assert comma.norms[0].qty == dot.norms[0].qty == Qty(Decimal("0.150"), Unit.KG)


class TestBorschtExample:
    @pytest.fixture(scope="class")
    @classmethod
    def program(cls) -> Program:
        return parse_file(BORSCHT)

    def test_counts(self, program):
        assert len(program.sources) == 2
        assert len(program.prices) == 22
        assert len(program.yields) == 1
        assert len(program.norms) == 11
        assert len(program.rules) == 1
        assert len(program.rounds) == 1
        assert len(program.checks) == 1
        assert len(program.statements) == 39
        assert isinstance(program.statements[0], Source)

    def test_sources(self, program):
        market, market2 = program.sources
        assert market == Source(
            id="market",
            title="Рынок, 15.01.2026",
            date="2026-01-15",
            line=2,
        )
        assert market2 == Source(
            id="market2",
            title="Рынок, 01.02.2026 (новая цена муки)",
            date="2026-02-01",
            line=3,
        )
        assert set(program.sources_by_id) == {"market", "market2"}

    def test_prices(self, program):
        flour = [p for p in program.prices if p.item == "flour"]
        assert len(flour) == 2
        assert flour[0] == Price(
            item="flour", money=Money(4590), unit=Unit.KG, source="market", line=15
        )
        assert flour[1] == Price(
            item="flour", money=Money(5200), unit=Unit.KG, source="market2", line=27
        )
        oil = next(p for p in program.prices if p.item == "oil")
        assert oil.unit is Unit.L
        assert oil.money == Money(18000)
        assert all(p.source in program.sources_by_id for p in program.prices)

    def test_market2_is_full_price_list(self, program):
        market = {p.item: p for p in program.prices if p.source == "market"}
        market2 = {p.item: p for p in program.prices if p.source == "market2"}
        assert market.keys() == market2.keys()
        for item, price in market.items():
            assert market2[item].unit is price.unit
            if item == "flour":
                assert market2[item].money == Money(5200)
            else:
                assert market2[item].money == price.money
        for item in market:
            assert [p.source for p in program.prices if p.item == item] == [
                "market",
                "market2",
            ]

    def test_yield(self, program):
        (yld,) = program.yields
        assert yld == Yield(
            dish="borscht", qty=Qty(Decimal("10"), Unit.PORTION), line=29
        )

    def test_norms(self, program):
        salt = next(n for n in program.norms if n.item == "salt")
        assert salt == Norm(
            dish="borscht",
            item="salt",
            qty=Qty(Decimal("0.005"), Unit.KG),
            line=39,
        )
        oil = next(n for n in program.norms if n.item == "oil")
        assert oil.qty.unit is Unit.L
        assert len({n.item for n in program.norms}) == 11
        assert all(n.dish == "borscht" for n in program.norms)

    def test_rule(self, program):
        (rule,) = program.rules
        assert rule == Rule(
            dish="borscht",
            items=(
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
            ),
            line=43,
        )

    def test_round(self, program):
        assert program.rounds == (Round(dish="borscht", digits=2, line=44),)

    def test_check(self, program):
        (check,) = program.checks
        assert check == Check(
            dish="borscht",
            op="<=",
            money=Money(13000),
            message="Себестоимость порции борща не должна превышать 130 руб",
            line=45,
        )

    def test_items_and_dishes(self, program):
        assert program.items == (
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
        )
        assert program.dishes == ("borscht",)


class TestAlias:
    """Шаг 9: ``alias "<оригинал из прайса>" = <item>`` — словарь для импорта."""

    def test_alias_parses_into_ast(self):
        program = parse('alias "Мука в/с" = flour\n')
        expected = Alias(original="Мука в/с", slug="flour", line=1)
        assert program.aliases == (expected,)
        assert program.statements == (expected,)
        assert isinstance(program.aliases[0], Alias)
        assert program.aliases_by_original == {"Мука в/с": "flour"}
        # alias не объявляет item и не влияет на items/dishes
        assert program.items == ()
        assert program.dishes == ()

    def test_alias_with_source_and_price_line(self):
        text = (
            'alias "Мука в/с" = flour\n'
            'alias "Соль" = salt\n'
            'source s "Магазин"\n'
            "price flour 60,00 per kg from s\n"
        )
        program = parse(text)
        assert program.aliases == (
            Alias(original="Мука в/с", slug="flour", line=1),
            Alias(original="Соль", slug="salt", line=2),
        )
        assert [type(s) for s in program.statements] == [Alias, Alias, Source, Price]
        assert program.aliases_by_original == {
            "Мука в/с": "flour",
            "Соль": "salt",
        }
        assert program.items == ("flour",)

    def test_alias_line_numbers_after_comments_and_blank(self):
        program = parse('# шапка\n\nalias "Соль" = salt\n')
        assert program.aliases[0].line == 3

    def test_alias_different_originals_same_slug_ok(self):
        text = (
            'alias "Мука в/с" = flour\n'
            'alias "Мука пшеничная" = flour\n'
            'alias "Соль" = salt\n'
        )
        program = parse(text)
        assert len(program.aliases) == 3
        assert program.aliases_by_original == {
            "Мука в/с": "flour",
            "Мука пшеничная": "flour",
            "Соль": "salt",
        }

    def test_alias_original_is_stripped(self):
        program = parse('alias "  Мука в/с  " = flour\n')
        assert program.aliases[0].original == "Мука в/с"

    def test_alias_original_may_contain_equals_and_hash(self):
        program = parse('alias "а = б # не комментарий" = item1\n')
        assert program.aliases[0].original == "а = б # не комментарий"
        assert program.aliases[0].slug == "item1"

    def test_duplicate_alias_original_error_with_line(self):
        text = 'alias "Мука в/с" = flour\nalias "Мука в/с" = flour2\n'
        err = error_of(text)
        assert err.line == 2
        assert "уже объявлен в строке 1" in str(err)
        assert "Мука в/с" in str(err)

    def test_duplicate_alias_original_after_strip_error(self):
        text = 'alias "Мука в/с" = flour\nalias "  Мука в/с " = flour2\n'
        err = error_of(text)
        assert err.line == 2
        assert "уже объявлен в строке 1" in str(err)

    def test_empty_alias_original_error(self):
        for text in ('alias "" = flour\n', 'alias "   " = flour\n'):
            err = error_of(text)
            assert err.line == 1
            assert "пуст" in str(err).lower()

    def test_alias_requires_quoted_original(self):
        err = error_of("alias x = flour\n")
        assert err.line == 1
        assert "кавычк" in str(err)

    def test_alias_requires_slug_ident(self):
        err = error_of('alias "x" = 1\n')
        assert err.line == 1 and "идентификатор" in str(err)
        err = error_of('alias "x" = "flour"\n')
        assert err.line == 1 and "идентификатор" in str(err)
        err = error_of('alias "x" = flour-2\n')
        assert err.line == 1

    def test_alias_requires_equals(self):
        err = error_of('alias "x" flour\n')
        assert err.line == 1 and "=" in str(err)
        err = error_of('alias "x" == flour\n')
        assert err.line == 1 and "=" in str(err)

    def test_alias_extra_tokens_error(self):
        err = error_of('alias "x" = flour extra\n')
        assert err.line == 1
        assert "лишний текст" in str(err)

    def test_alias_error_has_column(self):
        err = error_of('alias   "x" flour\n')
        assert err.line == 1
        assert err.column is not None and err.column > 1

    def test_borscht_without_alias_has_empty_aliases(self):
        program = parse_file(BORSCHT)
        assert program.aliases == ()
        assert program.aliases_by_original == {}


class TestSyntaxErrors:
    def test_error_line_number_after_comments_and_blanks(self):
        text = '# header\n\nsource s "S"\n\nprice a 1,00 per kg from s\nyield d 10\n'
        err = error_of(text)
        assert err.line == 6
        assert "единица" in str(err)

    def test_error_line_number_middle(self):
        text = 'source s "S"\nprice a 1,00 per kg from s\nprice b 2,00 per kg\n'
        err = error_of(text)
        assert err.line == 3
        assert "from" in str(err)

    def test_unknown_statement(self):
        err = error_of('source s "S"\nfoo bar\n')
        assert err.line == 2
        assert "foo" in str(err) and "неизвестное утверждение" in str(err)

    def test_syntax_error_message_includes_line(self):
        err = error_of("foo\n")
        assert "Строка 1" in str(err)

    def test_bad_money(self):
        err = error_of('source s "S"\nprice a 1,234 per kg from s\n')
        assert err.line == 2
        assert "денежн" in str(err).lower()

    def test_bad_unit(self):
        err = error_of('source s "S"\nprice a 1,00 per liter from s\n')
        assert err.line == 2
        assert "liter" in str(err)

    def test_missing_from(self):
        err = error_of('source s "S"\nprice a 1,00 per kg\n')
        assert err.line == 2 and "from" in str(err)

    def test_extra_tokens_at_end(self):
        err = error_of('source s "S" extra\n')
        assert err.line == 1
        assert "лишний текст" in str(err)

    def test_unclosed_quote(self):
        err = error_of('source s "незакрыто\n')
        assert err.line == 1
        assert "кавычк" in str(err)

    def test_unknown_character(self):
        text = 'source s "S" @\n'
        err = error_of(text)
        assert err.line == 1
        assert err.column == text.index("@") + 1
        assert "символ" in str(err)

    def test_error_has_column(self):
        err = error_of('source s "S"\nprice a 1,00 kg from s\n')
        assert err.line == 2
        assert err.column is not None and err.column > 1

    def test_norm_missing_per_portion(self):
        err = error_of('source s "S"\nprice a 1,00 per kg from s\nnorm d a 0,150 kg\n')
        assert err.line == 3 and "per" in str(err)

    def test_norm_wrong_tail(self):
        err = error_of(
            'source s "S"\nprice a 1,00 per kg from s\nnorm d a 0,150 kg per kg\n'
        )
        assert err.line == 3 and "portion" in str(err)

    def test_yield_not_portion(self):
        err = error_of("yield d 10 kg\n")
        assert err.line == 1
        assert "portion" in str(err)

    def test_yield_missing_unit(self):
        err = error_of('source s "S"\nyield d 10\n')
        assert err.line == 2

    def test_bad_date_format(self):
        err = error_of('source s "S" date "15.01.2026"\n')
        assert err.line == 1 and "дата" in str(err).lower()

    def test_bad_date_calendar(self):
        err = error_of('source s "S" date "2026-02-30"\n')
        assert err.line == 1 and "дата" in str(err).lower()


class TestSemanticValidation:
    def test_duplicate_item_in_sum(self):
        text = (
            'source s "S"\n'
            "price a 1,00 per kg from s\n"
            "price b 2,00 per kg from s\n"
            "rule d = sum(a, b, a)\n"
        )
        err = error_of(text)
        assert err.line == 4
        assert "a" in str(err) and "sum" in str(err)

    def test_undeclared_source_in_price(self):
        err = error_of("price a 1,00 per kg from market\n")
        assert err.line == 1
        assert "market" in str(err) and "не объявлен" in str(err)

    def test_source_declared_after_price_is_error(self):
        text = 'price a 1,00 per kg from market\nsource market "Рынок"\n'
        err = error_of(text)
        assert err.line == 1
        assert "market" in str(err)

    def test_duplicate_source_id(self):
        err = error_of('source s "A"\nsource s "B"\n')
        assert err.line == 2 and "уже объявлен" in str(err)

    def test_round_digits_out_of_range(self):
        for digits in ("3", "-1", "10"):
            err = error_of(f"round d {digits}\n")
            assert err.line == 1
            assert "0..2" in str(err)

    def test_round_digits_must_be_integer(self):
        err = error_of("round d 2,5\n")
        assert err.line == 1 and "цел" in str(err)

    def test_round_digits_missing(self):
        err = error_of("round d\n")
        assert err.line == 1

    def test_check_invalid_op(self):
        err = error_of("check d = 130,00\n")
        assert err.line == 1
        assert "=" in str(err) and "операц" in str(err)

    def test_check_invalid_op_double_gt(self):
        err = error_of("check d >> 5,00\n")
        assert err.line == 1

    def test_empty_sum_is_error(self):
        err = error_of("rule d = sum()\n")
        assert err.line == 1 and "sum" in str(err)

    def test_rule_missing_comma(self):
        err = error_of("rule d = sum(a b)\n")
        assert err.line == 1 and "sum" in str(err)

    def test_rule_unclosed_sum(self):
        err = error_of("rule d = sum(a, b\n")
        assert err.line == 1

    def test_duplicate_rule_for_dish(self):
        err = error_of('source s "S"\nrule d = sum(a)\nrule d = sum(b)\n')
        assert err.line == 3 and "уже задан" in str(err)

    def test_duplicate_yield(self):
        err = error_of("yield d 10 portion\nyield d 20 portion\n")
        assert err.line == 2 and "уже объявлен" in str(err)

    def test_duplicate_norm(self):
        text = (
            'source s "S"\n'
            "price a 1,00 per kg from s\n"
            "norm d a 1 kg per portion\n"
            "norm d a 2 kg per portion\n"
        )
        err = error_of(text)
        assert err.line == 4 and "уже задан" in str(err)

    def test_duplicate_round(self):
        err = error_of("round d 1\nround d 2\n")
        assert err.line == 2 and "уже задан" in str(err)

    def test_same_item_prices_from_different_sources_allowed(self):
        text = (
            'source s1 "A"\n'
            'source s2 "B"\n'
            "price a 1,00 per kg from s1\n"
            "price a 1,50 per kg from s2\n"
        )
        program = parse(text)
        assert [p.money for p in program.prices] == [Money(100), Money(150)]


class TestCheckStatement:
    @pytest.mark.parametrize("op", ["<", "<=", ">", ">=", "==", "!="])
    def test_all_ops_valid(self, op):
        program = parse(f"check d {op} 130,00\n")
        assert program.checks[0].op == op

    def test_without_message(self):
        program = parse("check borscht >= 130,00\n")
        (check,) = program.checks
        assert check == Check(
            dish="borscht", op=">=", money=Money(13000), message=None, line=1
        )

    def test_with_message(self):
        program = parse('check borscht >= 130,00 "минимум 130 руб"\n')
        assert program.checks[0].message == "минимум 130 руб"

    def test_check_ops_constant(self):
        assert set(CHECK_OPS) == {"<", "<=", ">", ">=", "==", "!="}

    def test_multiple_checks_allowed(self):
        program = parse("check d >= 50,00\ncheck d <= 130,00\n")
        assert len(program.checks) == 2


class TestRoundParsing:
    @pytest.mark.parametrize("digits", [0, 1, 2])
    def test_valid_digits(self, digits):
        program = parse(f"round d {digits}\n")
        assert program.rounds[0] == Round(dish="d", digits=digits, line=1)


class TestParseApi:
    def test_parse_rejects_non_str(self):
        with pytest.raises(TypeError):
            parse(b'source s "S"\n')

    def test_bom_is_tolerated(self):
        program = parse('\ufeffsource s "S"\n')
        assert program.sources[0].id == "s"




