"""Независимые регрессионные проверки сверки, неоднозначных справочников и границ."""
import calendar
import json
import random
import sys
import tempfile
import unittest
from datetime import date
from decimal import Decimal, localcontext
from itertools import permutations
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skill" / "scripts"))

from rules import DUP, NORMAL, OVER, PARTIAL, QUERY, RECALC, decide, exact_sum, indexes
from report import create_report
from response import ACTIONS, chat_reply, facts


class RuleRegressions(unittest.TestCase):
    def setUp(self):
        self.store = {"line": 2, "id": "Т-01", "account": "0003", "meter": "A-0004"}
        self.period = date(2024, 2, 1)
        self.norm = {"line": 7, "id": "Т-01", "period": self.period, "since": self.period,
                     "version": "II", "unit": "кВт·ч", "norm_qty": 100, "norm_net": 200}
        self.row = dict(self.store, qty=110, net=220, period=self.period, start=self.period,
                        end=date(2024, 2, 29), doc="№001", type="основное", unit="кВт·ч")
        self.thresholds = (Decimal("10"), Decimal("10"))

    def evaluate(self, row=None, norms=None, seen=None, trace=None):
        directory, rates = indexes([self.store], [self.norm] if norms is None else norms)
        return decide(self.row if row is None else row, directory, rates, {} if seen is None else seen,
                      self.thresholds, trace=trace)

    def test_numeric_zero_identifiers_have_the_same_meaning_as_text(self):
        self.store["id"] = 0
        self.norm["id"] = "0"
        seen = {}
        first = self.evaluate(dict(self.row, id=0, doc=0), seen=seen)[0]
        second = self.evaluate(dict(self.row, id="0", doc="0", line=3), seen=seen)[0]
        self.assertEqual((first[0], first[-2], second[-2]), ("0", NORMAL, DUP))

    def test_significant_characters_in_document_numbers_are_preserved(self):
        seen = {}
        for doc in ("Е-17", "Ё-17", "№17", "No17", "017", "17"):
            result, _, _ = self.evaluate(dict(self.row, doc=doc), seen=seen)
            self.assertEqual(result[-2], NORMAL, doc)
        result, _, _ = self.evaluate(dict(self.row, doc=" е-17 ", line=3), seen=seen)
        self.assertEqual((result[-2], result[-1]), (DUP, "Дубль исходной строки 2"))

    def test_conflicting_repeat_keeps_first_and_identifies_changed_fields(self):
        seen = {}
        first, _, _ = self.evaluate(seen=seen)
        conflict, rule, action = self.evaluate(dict(self.row, line=4, qty=120, net=230,
                                                     meter="A-004"), seen=seen)
        self.assertEqual(first[-2], NORMAL)
        self.assertEqual((conflict[-2], rule), (DUP, 3))
        for token in ("строки 2", "потребление", "сумма без НДС", "счётчик"):
            self.assertIn(token, conflict[-1])
        self.assertNotIn("лицевой счёт", conflict[-1])
        self.assertIn("первичным документом", action)
        self.assertEqual(conflict[4:11], [None] * 7)
        equal_copy, _, _ = self.evaluate(dict(self.row, line=5), seen=seen)
        self.assertEqual(equal_copy[-1], "Дубль исходной строки 2")

    def test_equivalent_cell_formatting_does_not_make_a_conflicting_duplicate(self):
        seen = {}
        self.evaluate(seen=seen)
        result, _, _ = self.evaluate(dict(self.row, line=3, qty="110,00", net="220.00",
                                         start="01.02.2024", end="2024-02-29", unit="kWh"), seen=seen)
        self.assertEqual(result[-1], "Дубль исходной строки 2")

    def test_exact_copies_of_effective_norm_have_a_single_meaning(self):
        earlier = dict(self.norm, line=5, since="2024-01-01", version="I", norm_qty=5000)
        copy = dict(self.norm, line=9, norm_qty="100,00", norm_net="200.00", unit="kWh")
        future = dict(self.norm, line=10, since="2024-02-02", version="III", norm_net=0)
        for norms in permutations([earlier, self.norm, copy, future]):
            trace = {}
            result, _, _ = self.evaluate(norms=norms, trace=trace)
            self.assertEqual((result[-2], result[6]), (NORMAL, "II"))
            self.assertEqual((trace["store"]["line"], trace["norm"]["line"]), (2, 7))

    def test_same_date_conflicting_fields_require_clarification(self):
        for change in ({"version": "III"}, {"norm_qty": 101}, {"norm_net": 201}, {"unit": "кВт"}):
            with self.subTest(change=change):
                trace = {}
                conflict = dict(self.norm, line=8, **change)
                result, rule, _ = self.evaluate(norms=[self.norm, conflict], trace=trace)
                self.assertEqual((result[-2], result[-1], rule), (QUERY, "Неоднозначная версия норматива", 6))
                self.assertNotIn("norm", trace)
                self.assertEqual(result[4:11], [None] * 7)

    def test_missing_effective_date_is_not_guessed(self):
        bad = dict(self.norm, since="неизвестно", norm_qty=5000)
        result, rule, _ = self.evaluate(norms=[self.norm, bad])
        self.assertEqual((result[-2], result[-1], rule), (QUERY, "Неизвестна дата действия норматива", 6))

    def test_season_does_not_transfer_norm_to_the_same_month_in_another_year(self):
        for period in (date(2023, 2, 1), date(2024, 1, 1), date(2024, 3, 1), date(2025, 2, 1)):
            end = period.replace(day=calendar.monthrange(period.year, period.month)[1])
            result, rule, _ = self.evaluate(dict(self.row, period=period, start=period, end=end))
            self.assertEqual((result[-2], result[-1], rule), (QUERY, "Нет норматива", 6))

    def test_partial_leap_february_and_rule_precedence(self):
        seen = {}
        partial = dict(self.row, end=date(2024, 2, 28))
        self.assertEqual(self.evaluate(partial, norms=[])[0][-2], PARTIAL)
        correction = dict(partial, type="перерасчёт")
        self.assertEqual(self.evaluate(correction, norms=[], seen=seen)[0][-2], RECALC)
        self.assertEqual(self.evaluate(dict(correction, line=3), norms=[], seen=seen)[0][-2], DUP)

    def test_threshold_uses_the_unrounded_value_for_each_dimension(self):
        checks = [("qty", "110.0000000000000000000000000001", OVER),
                  ("qty", "110.0000000000000000000000000000", NORMAL),
                  ("qty", "109.9999999999999999999999999999", NORMAL),
                  ("net", "220.0000000000000000000000000001", OVER)]
        for field, raw, expected in checks:
            with self.subTest(field=field, raw=raw), localcontext() as ctx:
                ctx.prec = 10
                result, _, _ = self.evaluate(dict(self.row, **{field: raw}))
                self.assertEqual(result[-2], expected)

    def test_independent_energy_and_money_thresholds(self):
        self.thresholds = (Decimal("7.5"), Decimal("23"))
        row = dict(self.row, qty="107,5", net=246)
        self.assertEqual(self.evaluate(row)[0][-2], NORMAL)
        self.assertEqual(self.evaluate(dict(row, qty="107,51"))[0][-2], OVER)
        self.assertEqual(self.evaluate(dict(row, net="246,01"))[0][-2], OVER)

    def test_canceling_amounts_keep_small_remainder_in_any_order(self):
        values = [Decimal("12345678901234567890123.45"), Decimal("0.001"),
                  Decimal("-12345678901234567890123.45")]
        for sequence in permutations(values):
            self.assertEqual(exact_sum(sequence), Decimal("0.001"))

    def test_seeded_thresholds_against_integer_financial_oracle(self):
        """Для двух показателей проверяем 600 строк по независимой целочисленной формуле."""
        rng = random.Random(4317905)
        for _ in range(600):
            # Входы выражены в тысячных единицы. Настройки независимы, в сотых процента.
            nq, nn = (rng.randint(1, 1000000) for _ in range(2))
            eq, en = (rng.randint(0, 4000) for _ in range(2))
            q = nq * (10000 + eq) // 10000 + rng.choice((-1, 0, 1))
            n = nn * (10000 + en) // 10000 + rng.choice((-1, 0, 1))
            above = q * 10000 > nq * (10000 + eq) or n * 10000 > nn * (10000 + en)
            self.thresholds = (Decimal(eq).scaleb(-2), Decimal(en).scaleb(-2))
            norm = dict(self.norm, norm_qty=Decimal(nq).scaleb(-3), norm_net=Decimal(nn).scaleb(-3))
            row = dict(self.row, qty=Decimal(q).scaleb(-3), net=Decimal(n).scaleb(-3))
            result, _, _ = self.evaluate(row, [norm])
            self.assertEqual(result[-2], OVER if above else NORMAL, (nq, nn, q, n, eq, en))
            self.assertEqual(result[7], Decimal(q - nq).scaleb(-3))
            self.assertEqual(result[9], Decimal(n - nn).scaleb(-3))

    def test_conflicting_duplicates_in_both_orders_make_month_provisional(self):
        casebook = self.row | {"file": "Начисления.xlsx", "sheet": "Начисления"}
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "Сверка.xlsx"
            for first_qty, second_qty in ((100, 130), (130, 100)):
                with self.subTest(first_qty=first_qty):
                    rows = [dict(casebook, qty=first_qty, net=200, line=2),
                            dict(casebook, qty=second_qty, net=200, line=3)]
                    report = create_report({"stores": [self.store], "norms": [self.norm],
                                            "charges": rows}, path, self.thresholds)
                    self.assertEqual((report["exceptions"], report["exceeded"]), (1, int(first_qty > 110)))
                    alert, = report["monthly_alerts"]
                    self.assertIsNone(alert["over"])
                    self.assertEqual((alert["provisional_over"], alert["conflicting_repeats"], alert["omitted"]),
                                     (first_qty > 110, 1, 0))
                    self.assertIn(f"энергия {first_qty} / 100", alert["note"])
                    self.assertNotIn("энергия 230 /", alert["note"])
                    self.assertIn("Месяцев с конфликтующими копиями: 1.", report["summary"])
                    self.assertIn("Месячных превышений по сверенным документам: 0", report["notification"])
                    draft = dict(facts(report), advice={role: actions[0] for role, actions in ACTIONS.items()})
                    reply = chat_reply(json.dumps(draft), report)
                    self.assertIn("Месячный итог предварительный.",reply.split("Черновик уведомления.")[1])
                    wb = load_workbook(path)
                    try:
                        for sheet, column in (("Журнал решений", "G"), ("Отклонения", "M")):
                            for idx in (2, 3):
                                self.assertIn("Месячный итог предварительный.", wb[sheet][f"{column}{idx}"].value)
                        self.assertIn("Различаются поля: потребление", wb["Реестр исключений"]["F2"].value)
                        self.assertIn("Первая копия начисления", wb["Журнал решений"]["A3"].comment.text)
                    finally:
                        wb.close()

    def test_conflicting_rows_without_valid_primary_do_not_claim_zero_consumption(self):
        with tempfile.TemporaryDirectory() as temp:
            rows = [dict(self.row, unit="кВт", qty=40, line=2),
                    dict(self.row, unit="кВт", qty=50, line=3)]
            report = create_report({"stores": [self.store], "norms": [self.norm], "charges": rows},
                                   Path(temp) / "Сверка.xlsx", self.thresholds)
            alert, = report["monthly_alerts"]
            self.assertIsNone(alert["over"])
            self.assertIsNone(alert["provisional_over"])
            self.assertEqual(alert["omitted"], 1)
            self.assertIn("недостаточно данных для суммы", alert["note"])
            self.assertNotIn("энергия 0", alert["note"])
