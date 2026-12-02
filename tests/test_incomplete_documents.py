"""Порядок правил 1 и 3 при полностью известном ключе неполного документа."""
import json
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "skill/scripts"), str(ROOT / "tools")]

from chat_audit import reply_errors
from report import create_report
from response import chat_reply
from rules import DUP, NORMAL, OVER, QUERY, decide, indexes
from verify import content


class IncompleteDocumentTests(unittest.TestCase):
    def setUp(self):
        self.store = {"line": 2, "id": "Т-7", "name": "Точка", "meter": "A  735", "account": "0023"}
        self.norm = {"line": 3, "id": "Т-7", "period": "2024-02", "since": "2024-02-01",
                     "version": "В", "norm_qty": 100, "norm_net": 500, "unit": "кВт·ч"}
        self.source = dict(self.store, period=date(2024, 2, 1), start="01.02.2024", end="29.02.2024",
                           doc="Е-001", type="основное", qty=100, net=500, unit="кВт·ч")
        self.directory, self.rates = indexes([self.store], [self.norm])

    def decide(self, changes, seen, line):
        trace = {}
        decision = decide(dict(self.source, **changes, line=line), self.directory, self.rates,
                          seen, (10, 10), trace)
        return decision[0], decision[1], trace

    def test_bill_identity_is_reserved_even_if_primary_quantity_cannot_be_read(self):
        for raw in (None, "не указано"):
            with self.subTest(raw=raw):
                seen = {}
                first, rule, _ = self.decide({"qty": raw}, seen, 4)
                self.assertEqual((first[-2], rule), (QUERY, 1))
                repeated, rule, trace = self.decide({"qty": 130}, seen, 9)
                self.assertEqual((repeated[-2], rule), (DUP, 3))
                self.assertEqual(repeated[4:11], [None] * 7)
                self.assertEqual(trace["conflicting_duplicate"]["line"], 4)
                self.assertIn("потребление", repeated[-1])

    def test_incomplete_business_key_does_not_consume_a_different_document(self):
        for changes in ({"id": None}, {"period": None}, {"doc": None}, {"type": None}, {"id": "иная точка"}):
            with self.subTest(changes=changes):
                seen = {}
                first, _, _ = self.decide(dict(changes, qty=None), seen, 4)
                self.assertEqual(first[-2], QUERY)
                next_bill, _, _ = self.decide({}, seen, 5)
                self.assertEqual(next_bill[-2], NORMAL)

    def test_missing_last_quantity_still_has_rule_one_and_only_one_monthly_document(self):
        scenarios = [([None, 130], [QUERY, DUP], None, 1), ([130, None], [OVER, QUERY], True, 0)]
        for values, statuses, provisional, omitted in scenarios:
            with self.subTest(values=values), tempfile.TemporaryDirectory() as temp:
                bills = [dict(self.source, qty=value, line=line) for line, value in enumerate(values, 2)]
                target = Path(temp) / "Сверка.xlsx"
                report = create_report({"stores": [self.store], "norms": [self.norm], "charges": bills},
                                       target, (10, 10))
                sheets = content(target)
                self.assertEqual([r[-2] for r in sheets["Отклонения"][1:]], statuses)
                alert, = report["monthly_alerts"]
                self.assertIsNone(alert["over"])
                self.assertEqual((alert["provisional_over"], alert["conflicting_repeats"], alert["omitted"]),
                                 (provisional, 1, omitted))
                if provisional is None:
                    self.assertIn("недостаточно данных", alert["note"])
                reply = chat_reply(json.dumps({"deviations": "compare_plan", "exceptions": "verify_source"}), report)
                self.assertEqual(reply_errors(reply, sheets), [])
                self.assertTrue(reply_errors(reply.replace("Месяцев с конфликтующими копиями: 1.", ""), sheets))

    def test_meter_spacing_means_the_same_for_lookup_and_duplicate_comparison(self):
        seen = {}
        self.assertEqual(self.decide({}, seen, 2)[0][-2], NORMAL)
        secondary, _, trace = self.decide({"meter": "A 735"}, seen, 3)
        self.assertEqual(secondary[-2], DUP)
        self.assertIn("Различаются поля: счётчик", secondary[-1])
        self.assertIn("conflicting_duplicate", trace)
        independent, _, _ = self.decide({"meter": "A 735", "doc": "Е-002"}, seen, 4)
        self.assertEqual(independent[-2], QUERY)
        self.assertIn("счётчик отличается", independent[-1])
