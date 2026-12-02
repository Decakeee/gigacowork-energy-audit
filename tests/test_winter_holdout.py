"""Независимая разметка зимней пачки и проверка смены версии на границе года."""
from datetime import date
import hashlib
from pathlib import Path
import sys
import tempfile
import unittest

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / path) for path in ("fixtures", "tools", "skill/scripts")]
from generate_winter import LABELS, generate
from reconcile import run
from verify import content, score

DATASET = ROOT / "fixtures/Зима"
LABELS_SHA = "ccfea3a0a7403589f1bba48eb1253ec3886214c3d145bd9c4b6bc9e52f4cd9f8"


class WinterHoldoutTests(unittest.TestCase):
    def test_published_labels_and_contents_are_reproducible(self):
        labels = LABELS.read_text(encoding="utf-8").encode("utf-8")
        self.assertEqual(hashlib.sha256(labels).hexdigest(), LABELS_SHA)
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp)
            generate(target)
            self.assertEqual(len(list(target.rglob("*.xlsx"))), 4)
            for path in target.rglob("*.xlsx"):
                self.assertEqual(content(path), content(DATASET / path.relative_to(target)))
        for name, count in (("Документы", 28), ("Планы", 25), ("Справочник", 10)):
            sheet, = content(DATASET / "Вход" / (name + ".xlsx")).values()
            self.assertEqual(len(sheet) - 1, count)

    def test_all_rows_alerts_and_notification_match_the_frozen_labels(self):
        with tempfile.TemporaryDirectory() as tmp:
            report = run(sorted((DATASET / "Вход").glob("*.xlsx")), Path(tmp))
            result = score(report["file"], DATASET / "Эталон.xlsx")
        self.assertTrue(result["schema"], result["schema_errors"])
        self.assertEqual((result["exact"], result["total"], result["invented"], result["errors"]), (28, 28, 0, []))
        self.assertEqual([report[k] for k in ("normal", "exceeded", "exceptions", "questions")], [7, 8, 4, 9])
        self.assertEqual(report["documents"], ["СК-41", "Д-02", "Я-02", "Д-03", "Я-03"])
        self.assertIn("и ещё 3", report["notification"])
        months = [(a["store"], a["period"], a["over"], a["omitted"]) for a in report["monthly_alerts"]]
        self.assertEqual(months, [("СЕВ-06", "2025-12", True, 0), ("СЕВ-06", "2026-01", False, 1)])

    def test_moving_a_future_version_to_january_first_affects_only_its_store_and_period(self):
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp)
            generate(target)
            path = target / "Вход/Планы.xlsx"
            book = load_workbook(path)
            try:
                sheet = book.active
                by_name = {cell.value: cell.column for cell in sheet[1]}
                record, = (row for row in list(sheet.rows)[1:] if row[by_name["Версия"] - 1].value == "Я-3")
                record[by_name["Действует с"] - 1].value = date(2026, 1, 1)
                book.save(path)
            finally:
                book.close()
            report = run(list((target / "Вход").glob("*.xlsx")), target / "расчёт")
            observed = content(report["file"])["Отклонения"]
        expected = content(DATASET / "Эталон.xlsx")["Отклонения"]
        changed = [i for i, (actual, gold) in enumerate(zip(observed, expected), 1) if actual != gold]
        self.assertEqual(changed, [3])
        self.assertEqual(observed[2][-2:], ("Требуется уточнение", "Неоднозначная версия норматива"))
        self.assertEqual(observed[2][4:11], (None,) * 7)
        self.assertEqual((report["exceeded"], report["questions"]), (7, 10))


if __name__ == "__main__":
    unittest.main()
