"""Выбор нормативной версии ограничен тем же магазином при сходных кодах точек."""
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "skill" / "scripts"))
from inputs import identifier
from reconcile import run
from rules import NORMAL, QUERY, decide, indexes


class StoreCodeScopeTests(unittest.TestCase):
    def setUp(self):
        self.store = {"line": 2, "id": "Е-0001", "name": "Магазин Е", "account": "0023", "meter": "A-12"}
        self.bill = dict(self.store, period="2024-02", start="2024-02-01", end="2024-02-29", doc="Д-7",
                         type="основное", qty=110, net=500, unit="кВт·ч")
        self.plan = {"line": 2, "id": "е.01", "period": "2024-02", "since": "2024-01-01",
                     "version": "Своя", "norm_qty": 150, "norm_net": 500, "unit": "кВт·ч"}
        self.foreign = dict(self.plan, line=3, id="Ё-01", since="2024-02-01",
                            version="Чужая", norm_qty=50)

    def test_allowed_formatting_and_semantic_boundaries(self):
        own = identifier("ТТ-01-02")
        for variant in (" тт_1.2 ", "ТТ 01 002", "тт‑1–0002", "ТТ.001_02"):
            self.assertEqual(identifier(variant), own)
        self.assertNotEqual(identifier("ТТ-0102"), own)
        for left, right in (("Е-01", "Ё-01"), ("С+1", "С-1"), ("М-No01", "М-№01"),
                            ("ТТ-01/02", "ТТ-01-02"), ("М-1", "M-1")):
            self.assertNotEqual(identifier(left), identifier(right), (left, right))
        self.assertEqual(identifier("е\u0308-001"), identifier("Ё_1"))
        self.assertEqual(identifier(" - ..! "), "")

    def test_later_foreign_version_cannot_replace_own_norm(self):
        for own, foreign in (("Е-01", "Ё-01"), ("С-01", "С+01"), ("М-NO01", "М-№01")):
            for foreign_since in ("2024-01-01", "2024-02-01", "опрeделяется"):
                with self.subTest(own=own, foreign=foreign, foreign_since=foreign_since):
                    norms = [dict(self.foreign, id=foreign, since=foreign_since), dict(self.plan, id=own)]
                    directory, rates = indexes([dict(self.store, id=own)], norms)
                    result, rule, _ = decide(dict(self.bill, id=own), directory, rates, {}, (10, 10))
                    self.assertEqual((result[-2], result[4], result[6], rule), (NORMAL, 150, "Своя", 8))

    def test_foreign_only_norm_or_directory_requires_clarification(self):
        directory, rates = indexes([self.store], [self.foreign])
        result, rule, _ = decide(self.bill, directory, rates, {}, (10, 10))
        self.assertEqual((rule, result[-2], result[-1]), (6, QUERY, "Нет норматива"))
        self.assertEqual(result[4:11], [None] * 7)
        directory, rates = indexes([dict(self.store, id="Ё-001")], [self.plan])
        result, rule, _ = decide(self.bill, directory, rates, {}, (10, 10))
        self.assertEqual((rule, result[-2], result[-1]), (2, QUERY, "Магазин не найден"))

    def test_xlsx_selects_own_source_for_each_visually_similar_store(self):
        tables = [
            ("Точки", ["ID магазина", "Название", "Лицевой счёт", "Счётчик"],
             ["id", "name", "account", "meter"], [self.store, dict(self.store, id="Ё-1", account="0040")]),
            ("Счета", ["ID магазина", "Период", "Начало периода", "Конец периода", "Номер документа",
                       "Тип начисления", "Потребление", "Сумма без НДС", "Единица измерения", "Лицевой счёт", "Счётчик"],
             ["id", "period", "start", "end", "doc", "type", "qty", "net", "unit", "account", "meter"],
             [self.bill, dict(self.bill, id="ё_001", account="0040")]),
            ("Планы", ["ID магазина", "Период", "Действует с", "Версия", "Норматив потребления",
                       "Норматив суммы", "Единица измерения"], ["id", "period", "since", "version", "norm_qty", "norm_net", "unit"],
             [self.plan, self.foreign]),
        ]
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp)
            for name, headers, fields, records in tables:
                book = Workbook()
                book.active.append(headers)
                for record in records:
                    book.active.append([record[k] for k in fields])
                book.save(folder / (name + ".xlsx"))
                book.close()
            result = run(list(folder.glob("*.xlsx")), folder / "out")
            self.assertEqual((result["normal"], result["exceeded"], result["questions"], result["exceptions"]),
                             (1, 1, 0, 0))
            book = load_workbook(result["file"])
            try:
                page = book["Отклонения"]
                self.assertEqual((page["A2"].value, page["E2"].value, page["G2"].value), ("Е-0001", 150, "Своя"))
                self.assertEqual((page["A3"].value, page["E3"].value, page["G3"].value), ("Ё-1", 50, "Чужая"))
            finally:
                book.close()
