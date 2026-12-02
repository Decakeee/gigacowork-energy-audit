"""Проверка того, какие искажения может различить эксперимент с двумя порогами."""
from copy import deepcopy
import json
from pathlib import Path
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
from threshold_study import DATASETS, inspect_case, read_sheets, run


class ThresholdStudyTests(unittest.TestCase):
    def run_case(self, dataset, energy, money):
        source = DATASETS[dataset]
        with tempfile.TemporaryDirectory() as tmp:
            config = Path(tmp) / "thresholds.json"
            config.write_text(json.dumps({"consumption_pct": energy, "net_amount_pct": money}), encoding="utf-8")
            summary = run(list((source / "Вход").glob("*.xlsx")), Path(tmp) / "result", config)
            actual = read_sheets(summary["file"])
        return read_sheets(source / "Эталон.xlsx"), actual, summary

    def test_equal_totals_with_axes_reversed_identify_different_documents(self):
        gold, actual, summary = self.run_case("base", 10, 20)
        first = inspect_case(gold, actual, summary, (10, 20))
        gold, other, other_summary = self.run_case("base", 20, 10)
        second = inspect_case(gold, other, other_summary, (20, 10))
        self.assertEqual(len(first["flagged"]), 3)
        self.assertEqual(len(second["flagged"]), 3)
        self.assertEqual(set(first["flagged"]) - set(second["flagged"]), {"4 · Э-003", "13 · Э-012"})
        self.assertEqual(set(second["flagged"]) - set(first["flagged"]), {"5 · Э-004", "14 · Э-013"})
        with self.assertRaisesRegex(ValueError, "ожидался статус"):
            inspect_case(gold, actual, summary, (20, 10))

    def test_version_and_manual_reason_are_checked_when_status_totals_match(self):
        gold, actual, summary = self.run_case("base", 10, 10)
        result = inspect_case(gold, actual, summary, (10, 10))
        self.assertEqual(result["strict_boundaries"], {"energy": 3, "money": 3})
        for column, message, wanted_status in (
            (6, "норматив, версия", "Превышение"),
            (-1, "основание ручной проверки", "Исключение: неполный месяц"),
        ):
            with self.subTest(column=column):
                changed = deepcopy(actual)
                details = changed["Отклонения"]
                idx = next(i for i, row in enumerate(details) if row[-2] == wanted_status)
                record = list(details[idx])
                record[column] = "Подмена"
                details[idx] = tuple(record)
                with self.assertRaisesRegex(ValueError, message):
                    inspect_case(gold, changed, summary, (10, 10))

    def test_month_omissions_and_question_counts_are_checked(self):
        gold, actual, summary = self.run_case("monthly", 5, 20)
        result = inspect_case(gold, actual, summary, (5, 20))
        self.assertEqual(result["incomplete_months"], 1)
        changed = deepcopy(summary)
        partial = next(month for month in changed["monthly_alerts"] if month["omitted"])
        partial["omitted"] = 0
        with self.assertRaisesRegex(ValueError, "исключённых документов"):
            inspect_case(gold, actual, changed, (5, 20))
        with self.assertRaisesRegex(ValueError, "Счётчики"):
            inspect_case(gold, actual, dict(summary, questions=summary["questions"] + 1), (5, 20))


if __name__ == "__main__":
    unittest.main()
