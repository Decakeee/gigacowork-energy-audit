"""Контроль точной границы порога, отсутствующей суммы и группировки разрядов."""
from datetime import date
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "fixtures"))
from generate import CHARGES, NORMS, STORES, workbook


class NumericBoundaryCases(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        """Запускает штатный CLI на трёх книгах; контрольные числа заданы вручную."""
        temp = tempfile.TemporaryDirectory()
        cls.addClassCleanup(temp.cleanup)
        folder = Path(temp.name)
        start, end = date(2024, 2, 1), date(2024, 2, 29)
        cases = [
            ("Точный порог", "110,0000", 100, 120),
            ("Сверх порога", "110,0001", 100, 120),
            ("Без суммы", 100, None, 240),
            ("Нулевая сумма", 100, 0, 240),
            ("Дефект числа", "1 00 0", 100, 120),
            ("Корректный разряд", "1\u202f000,0", 100, 120),
        ]
        stores, norms, bills = [], [], []
        for i, (doc, qty, net, gross) in enumerate(cases, 1):
            point, account, meter = f"Т-{i}", f"00{i}", f"С-{i}"
            stores.append([point, point, account, meter, 100, "09–18", "работает"])
            norms.append([point, start, 100, "кВт·ч", 100, "А", start, "Февраль"])
            bills.append([point, account, meter, start, start, end, doc, "основное", qty,
                          "кВт·ч", None, net, None, gross])
        paths = []
        for name, headers, rows in (("Точки", STORES, stores), ("Планы", NORMS, norms), ("Счета", CHARGES, bills)):
            path = folder / f"{name}.xlsx"
            workbook(path, [(name, headers, rows)])
            paths.append(path)
        command = [sys.executable, str(ROOT / "skill/scripts/reconcile.py"), "--output-dir", str(folder), *map(str, paths)]
        proc = subprocess.run(command, check=True, capture_output=True, encoding="utf-8",
                              env=dict(os.environ, PYTHONIOENCODING="utf-8"))
        cls.summary = json.loads(proc.stdout)
        book = load_workbook(folder / "Сверка.xlsx", read_only=True, data_only=True)
        try:
            log = list(book["Журнал решений"].values)[1:]
            details = list(book["Отклонения"].values)[1:]
            cls.rows = {trace[1]: row for trace, row in zip(log, details)}
            cls.registry = {r[3] for r in list(book["Реестр исключений"].values)[1:]}
        finally:
            book.close()

    def test_strict_threshold_before_rounding_delta(self):
        self.assertEqual(self.rows["Точный порог"][-2], "В норме")
        row = self.rows["Сверх порога"]
        self.assertEqual(row[-2], "Превышение")
        self.assertAlmostEqual(row[7], 10.0001)
        self.assertAlmostEqual(row[8], 0.100001)

    def test_missing_net_and_zero_net_are_distinct_even_if_gross_is_known(self):
        missing, zero = self.rows["Без суммы"], self.rows["Нулевая сумма"]
        self.assertIsNone(missing[3])
        self.assertEqual(missing[-2], "Требуется уточнение")
        self.assertIsNone(missing[9])
        self.assertIn("Без суммы", self.registry)
        self.assertEqual((zero[3], zero[9], zero[-2]), (0, -100, "В норме"))

    def test_thousands_separators_must_form_complete_groups(self):
        bad, good = self.rows["Дефект числа"], self.rows["Корректный разряд"]
        self.assertIsNone(bad[2])
        self.assertEqual(bad[-2], "Требуется уточнение")
        self.assertEqual((good[2], good[-2]), (1000, "Превышение"))
        self.assertEqual(self.registry, {"Без суммы", "Дефект числа"})
        self.assertEqual([self.summary[k] for k in ("rows", "normal", "exceeded", "exceptions", "questions")],
                         [6, 2, 2, 0, 2])
