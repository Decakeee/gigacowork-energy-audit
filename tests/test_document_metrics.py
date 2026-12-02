"""Контрпримеры к оценке по одним счётчикам: число флагов может сохраниться при двух ошибках."""
from copy import deepcopy
from pathlib import Path
import sys
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
from document_metrics import check_no_escalation, compare, document_flags, input_types, measures
from verify import content


class DocumentMetricsTests(unittest.TestCase):
    def test_equal_counts_hide_missed_and_wrong_documents(self):
        baseline = ROOT / "fixtures"
        kinds = input_types(sorted((baseline / "Вход").glob("*.xlsx")))
        original = content(baseline / "Эталон.xlsx")
        observed = deepcopy(original)
        ledger = observed["Журнал решений"]
        for i, row in enumerate(ledger[1:], 1):
            if row[1] in ("Э-002", "Э-003"):
                new = list(row)
                new[-2] = "Превышение" if row[1] == "Э-002" else "В норме"
                ledger[i] = tuple(new)
        expected = document_flags(original, kinds)
        actual = document_flags(observed, kinds)
        self.assertEqual(sum(expected.values()), sum(actual.values()))
        metric = compare(expected, actual)
        self.assertEqual((metric["tp"], metric["fp"], metric["fn"], metric["tn"]), (4, 1, 1, 21))
        self.assertEqual(metric["precision"], .8)
        self.assertEqual(metric["recall"], .8)
        self.assertEqual({(case["error"], case["document_key"][2]) for case in metric["errors"]},
                         {("fp", "Э-002"), ("fn", "Э-003")})

    def test_same_document_is_counted_once_but_types_and_missing_keys_are_distinct(self):
        from datetime import date
        period = date(2026, 1, 1)
        rows = [("шапка",),
                (2, "С-1", "М-1", period, 8, "Превышение", ""),
                (3, "С-1", "М-1", period, 3, "Исключение: дубль", ""),
                (4, "С-1", "М-1", period, 4, "Исключение: перерасчёт", ""),
                (5, None, "М-1", period, 1, "Требуется уточнение", ""),
                (6, None, "М-1", period, 1, "Требуется уточнение", "")]
        kinds = {2: "основное", 3: "основное", 4: "перерасчет", 5: "основное", 6: "основное"}
        cases = document_flags({"Журнал решений": rows}, kinds)
        self.assertEqual(len(cases), 4)
        self.assertEqual(sum(cases.values()), 1)
        with self.assertRaisesRegex(ValueError, "состав|Состав"):
            compare(cases, {})

    def test_undefined_ratios_and_false_monthly_escalation(self):
        clean = {"tp": 0, "fp": 0, "fn": 0, "tn": 4}
        self.assertIsNone(measures(clean)["precision"])
        self.assertIsNone(measures(clean)["recall"])
        self.assertEqual(measures(dict(clean, fp=1))["precision"], 0)
        self.assertEqual(measures(dict(clean, fn=1))["recall"], 0)
        summary = {"rows": 4, "normal": 4, "exceeded": 0, "exceptions": 0, "questions": 0,
                   "monthly_alerts": [{"over": True}], "documents": [], "notification": "Превышений по проверенным строкам нет."}
        with self.assertRaisesRegex(ValueError, "ложную эскалацию"):
            check_no_escalation(summary, {"Реестр исключений": [("шапка",)]})
