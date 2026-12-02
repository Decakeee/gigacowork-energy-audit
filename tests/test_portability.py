"""Контроль четырёх Excel-выгрузок через поставляемый ZIP и проверка чувствительности замера."""
from pathlib import Path
import sys
import tempfile
import unittest

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
from verify import content
from verify_portability import ARCHIVE, FIXTURES, check_report, run


class InstalledPortabilityTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        space = tempfile.TemporaryDirectory()
        cls.addClassCleanup(space.cleanup)
        cls.folder = Path(space.name)
        cls.protocol = run(ARCHIVE, cls.folder)

    def test_four_installed_runs_match_all_sheets(self):
        trials = self.protocol["прогоны"]
        self.assertEqual([row["вариант"] for row in trials], ["исходный", "филиал", "бухгалтерия", "печать"])
        self.assertEqual(len({row["sha256_деловых_значений"] for row in trials}), 1)
        coverage = self.protocol["проверка_каждой_редакции"]
        self.assertEqual({name: row["проверено ячеек"] for name, row in coverage.items()},
                         {"Отклонения": 364, "Реестр исключений": 105, "Журнал решений": 196})
        # У повторной шапки и титула должен быть физический эффект, а первый дубль ссылается на строку 4.
        original_log = content(self.folder / "исходный/Сверка.xlsx")["Журнал решений"][1:]
        moved_log = content(self.folder / "печать/Сверка.xlsx")["Журнал решений"][1:]
        self.assertEqual([row[0] for row in original_log[:5]], [2, 3, 4, 5, 6])
        self.assertEqual([row[0] for row in moved_log[:5]], [4, 5, 6, 7, 9])
        self.assertEqual(moved_log[6][-1], "Дубль исходной строки 4")
        # Локализованное число обязано дойти до CLI как строка с разделителем тысяч.
        exported = content(self.folder / "бухгалтерия/Форма 87.xlsx")["Ведомость"]
        column = exported[0].index("Объём потребления, кВт·ч")
        self.assertEqual(exported[3][column], "1\u202f100,01")

    def test_field_errors_are_detected_even_if_status_counts_are_correct(self):
        gold = content(FIXTURES / "Эталон.xlsx")
        identity = {row[0]: row[0] for row in gold["Журнал решений"][1:]}
        baseline = self.folder / "исходный/Сверка.xlsx"
        mutations = [("Отклонения", "D2", 5001), ("Реестр исключений", "G2", "Принять без проверки"),
                     ("Журнал решений", "A2", 3)]
        for sheet, coordinate, wrong in mutations:
            with self.subTest(sheet=sheet):
                book = load_workbook(baseline)
                book[sheet][coordinate] = wrong
                modified = self.folder / "контрольный дефект.xlsx"
                book.save(modified)
                book.close()
                with self.assertRaisesRegex(ValueError, "расхождение с эталоном"):
                    check_report(modified, self.folder / "ожидаемые значения.xlsx", gold, identity)


if __name__ == "__main__":
    unittest.main()
