# -*- coding: utf-8 -*-
"""Тесты для Сметы Δ. Запуск: python -m unittest discover -s tests -v"""

import sys
import unittest
from decimal import Decimal
from io import StringIO
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import smeta  # noqa: E402


class ParseNumberTest(unittest.TestCase):
    def test_accepts_comma_and_dot(self):
        self.assertEqual(smeta.parse_number("12,5", 3), Decimal("12.5"))
        self.assertEqual(smeta.parse_number("500", 2), Decimal("500"))
        self.assertEqual(smeta.parse_number(" 0.75 ", 2), Decimal("0.75"))

    def test_accepts_grouped_thousands(self):
        for space in (" ", "\u00a0", "\u202f"):
            with self.subTest(space=space):
                self.assertEqual(smeta.parse_number(f"1{space}000", 2), Decimal("1000"))
                value = f"123{space}456{space}789,01"
                self.assertEqual(smeta.parse_number(value, 2), Decimal("123456789.01"))

    def test_rejects_invalid_grouping(self):
        for bad in ["12 34", "1  000", "1 0000", "1000 000", "1 000 000 000",
                    "1 000,0 1", "1 000,123", "-1 000", "1\t000"]:
            with self.subTest(bad=bad):
                with self.assertRaises(ValueError):
                    smeta.parse_number(bad, 2)

    def test_rejects_garbage(self):
        for bad in ["", "-5", "abc", "1.234", "1,2,3", "12.5.5"]:
            with self.subTest(bad=bad):
                with self.assertRaises(ValueError):
                    smeta.parse_number(bad, 2)


class FormattingTest(unittest.TestCase):
    def test_rub_uses_narrow_space_and_comma(self):
        self.assertEqual(smeta.rub(Decimal("1234.5")), "1\u202f234,50 ₽")

    def test_rub_signed(self):
        self.assertEqual(smeta.rub(Decimal("500"), True), "+500,00 ₽")
        self.assertEqual(smeta.rub(Decimal("-500"), True), "-500,00 ₽")
        self.assertEqual(smeta.rub(Decimal("0"), True), "0,00 ₽")

    def test_format_qty_is_compact(self):
        self.assertEqual(smeta.format_qty(Decimal("12.500")), "12,5")
        self.assertEqual(smeta.format_qty(Decimal("1.000")), "1")
        self.assertEqual(smeta.format_qty(Decimal("100")), "100")


class ReadEstimateTest(unittest.TestCase):
    def test_reads_semicolon_csv(self):
        data = "id;name;qty;price\npaint;Покраска;10;500\n"
        items = smeta.read_estimate(StringIO(data), "тест")
        self.assertEqual(items["paint"].total, Decimal("5000.00"))

    def test_reads_grouped_quantity_and_price(self):
        data = "id;name;qty;price\npaint;Покраска;1 000,125;2\u202f000.40\n"
        item = smeta.read_estimate(StringIO(data), "тест")["paint"]
        self.assertEqual(item.qty, Decimal("1000.125"))
        self.assertEqual(item.price, Decimal("2000.40"))

    def test_detects_comma_delimiter(self):
        data = "id,name,qty,price\npaint,Покраска,2,300\n"
        items = smeta.read_estimate(StringIO(data), "тест")
        self.assertEqual(items["paint"].total, Decimal("600.00"))

    def test_rejects_duplicate_ids(self):
        data = "id;name;qty;price\na;X;1;1\na;Y;1;1\n"
        with self.assertRaises(ValueError) as ctx:
            smeta.read_estimate(StringIO(data), "тест")
        self.assertIn("повторяется id", str(ctx.exception))

    def test_rejects_bad_header(self):
        data = "id;name;qty\nx;y;1\n"
        with self.assertRaises(ValueError):
            smeta.read_estimate(StringIO(data), "тест")

    def test_rejects_empty_estimate(self):
        with self.assertRaises(ValueError):
            smeta.read_estimate(StringIO("id;name;qty;price\n"), "тест")


class AnalyseTest(unittest.TestCase):
    def _demo(self):
        before = smeta.read_estimate(StringIO(smeta.DEMO_OLD), "демо old")
        after = smeta.read_estimate(StringIO(smeta.DEMO_NEW), "демо new")
        return smeta.analyse(before, after)

    def test_demo_totals(self):
        result = self._demo()
        self.assertEqual(result["old_total"], Decimal("8400.00"))
        self.assertEqual(result["new_total"], Decimal("10500.00"))
        self.assertEqual(result["delta"], Decimal("2100.00"))

    def test_demo_breakdown_sums_to_delta(self):
        result = self._demo()
        self.assertEqual(
            result["qty_effect"] + result["price_effect"] + result["scope_effect"],
            result["delta"],
        )

    def test_paint_paint_split(self):
        result = self._demo()
        paint = next(c for c in result["changes"] if c.code == "paint")
        # 10 -> 12 по 500 = +1000 за объём; 12 * (550 - 500) = +600 за цену.
        self.assertEqual(paint.qty_effect, Decimal("1000.00"))
        self.assertEqual(paint.price_effect, Decimal("600.00"))
        self.assertEqual(paint.delta, Decimal("1600.00"))

    def test_added_and_removed(self):
        result = self._demo()
        kinds = {c.code: c.kind for c in result["changes"]}
        self.assertEqual(kinds["delivery"], "added")
        self.assertEqual(kinds["cleanup"], "removed")
        self.assertEqual(result["counts"], {"added": 1, "removed": 1, "changed": 1})

    def test_identical_estimates(self):
        before = smeta.read_estimate(StringIO(smeta.DEMO_OLD), "old")
        after = smeta.read_estimate(StringIO(smeta.DEMO_OLD), "old")
        result = smeta.analyse(before, after)
        self.assertEqual(result["changes"], [])
        self.assertIn("Изменений нет", smeta.headline(result))

    def test_headline_mentions_verb_and_amount(self):
        text = smeta.headline(self._demo())
        self.assertIn("выросла", text)
        self.assertIn("2\u202f100,00 ₽", text)


class RenderTest(unittest.TestCase):
    def test_report_escapes_html(self):
        before = smeta.read_estimate(
            StringIO("id;name;qty;price\nx;<b>зло</b>;1;1\n"), "old"
        )
        after = smeta.read_estimate(
            StringIO("id;name;qty;price\nx;<script>bad()</script>;1;2\n"), "new"
        )
        html = smeta.build_report(smeta.analyse(before, after), "Тест")
        self.assertNotIn("<script>bad()", html)
        self.assertIn("&lt;script&gt;", html)

    def test_json_is_valid(self):
        import json

        before = smeta.read_estimate(StringIO(smeta.DEMO_OLD), "old")
        after = smeta.read_estimate(StringIO(smeta.DEMO_NEW), "new")
        payload = json.loads(smeta.build_json(smeta.analyse(before, after), "Тест"))
        self.assertEqual(payload["delta"], "2100.00")
        self.assertEqual(len(payload["changes"]), 3)


if __name__ == "__main__":
    unittest.main()
