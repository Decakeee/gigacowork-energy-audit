"""Проверка происхождения Excel-отчёта и повторного воспроизведения исходной задачи."""
import hashlib
import json
from pathlib import Path
import shutil
import sys
import tempfile
import unittest

from openpyxl import load_workbook
from openpyxl.comments import Comment

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "tools"), str(ROOT / "skill" / "scripts")]
from provenance import PROPERTY_NAME, retrieve
from reconcile import run
from replay import replay


class ReplayTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.temp = Path(temp.name)
        shutil.copytree(ROOT / "fixtures/Вход", self.temp / "input")
        self.files = sorted((self.temp / "input").glob("*.xlsx"))
        self.thresholds = self.temp / "policy.json"
        self.thresholds.write_bytes(b'{"consumption_pct":10,"net_amount_pct":10}')
        self.report = Path(run(self.files, self.temp / "out", self.thresholds)["file"])

    def test_correct_roles_hashes_and_reordered_inputs(self):
        book = load_workbook(self.report)
        try:
            data = retrieve(book)
            self.assertEqual(list(book.sheetnames), ["Отклонения", "Реестр исключений", "Журнал решений"])
            for role, name in (("norms", "Нормативы.xlsx"), ("charges", "Начисления.xlsx"),
                               ("stores", "Магазины.xlsx")):
                body = (self.temp / "input" / name).read_bytes()
                self.assertEqual(data["inputs"][role], {"name": name, "sha256": hashlib.sha256(body).hexdigest()})
            self.assertEqual(data["config_sha256"], hashlib.sha256(self.thresholds.read_bytes()).hexdigest())
            self.assertRegex(data["algorithm_sha256"], r"^[0-9a-f]{64}$")
            self.assertNotIn(str(self.temp), json.dumps(data, ensure_ascii=False))
        finally:
            book.close()
        prior = self.report.read_bytes()
        checked = replay(self.report, list(reversed(self.files)), self.thresholds)
        self.assertTrue(checked["passed"], checked)
        self.assertGreater(checked["checked_cells"], 300)
        self.assertEqual(self.report.read_bytes(), prior)

    def test_modified_input_bytes_and_config_even_if_all_financial_values_match(self):
        path = self.temp / "input/Магазины.xlsx"
        book = load_workbook(path)
        try:
            book.properties.title = "Та же таблица в другой выгрузке"
            book.save(path)
        finally:
            book.close()
        self.thresholds.write_bytes(self.thresholds.read_bytes() + b"\n")
        result = replay(self.report, self.files, self.thresholds)
        self.assertFalse(result["passed"])
        self.assertEqual({(d["где"], d["различие"]) for d in result["differences"]},
                         {("справочник магазинов", "SHA-256 исходных байтов"), ("Паспорт", "SHA-256 конфигурации")})

    def test_renamed_input_is_reported(self):
        old = self.files[0]
        self.files[0] = old.rename(old.with_name("Другая выгрузка.xlsx"))
        observed = replay(self.report, self.files, self.thresholds)
        self.assertFalse(observed["passed"])
        self.assertIn("имя исходной книги", [d["различие"] for d in observed["differences"]])

    def test_annotations_formulas_and_links_are_checked_separately(self):
        book = load_workbook(self.report)
        try:
            book["Отклонения"]["C2"] = "=1000"
            book["Журнал решений"]["A2"].comment = Comment("Другая строка поставщика", "Оператор")
            book["Отклонения"]["L2"].hyperlink.location = "'Журнал решений'!A100"
            book["Отклонения"]["I2"].number_format = "0.00"
            book.save(self.report)
        finally:
            book.close()
        result = replay(self.report, self.files, self.thresholds)
        self.assertFalse(result["passed"])
        self.assertEqual({d["где"] for d in result["differences"]},
                         {"Отклонения!C2", "Журнал решений!A2", "Отклонения!L2", "Отклонения!I2"})

    def test_missing_manifest_and_extra_sheet_are_detected(self):
        book = load_workbook(self.report)
        try:
            del book.custom_doc_props[PROPERTY_NAME]
            book.create_sheet("Дополнение")
            book.save(self.report)
        finally:
            book.close()
        result = replay(self.report, self.files, self.thresholds)
        self.assertFalse(result["passed"])
        self.assertEqual({d["где"] for d in result["differences"]}, {"Паспорт", "Книга"})

    def test_hidden_charge_cannot_disappear_from_the_reviewers_view(self):
        book = load_workbook(self.report)
        try:
            book["Отклонения"].row_dimensions[4].hidden = True
            book["Журнал решений"].column_dimensions["F"].hidden = True
            book.save(self.report)
        finally:
            book.close()
        result = replay(self.report, self.files, self.thresholds)
        self.assertFalse(result["passed"])
        self.assertEqual({(d["где"], d["различие"]) for d in result["differences"]},
                         {("Отклонения", "скрытые строки или колонки"),
                          ("Журнал решений", "скрытые строки или колонки")})

    def test_different_algorithm_is_reported_independently_of_cell_contents(self):
        book = load_workbook(self.report)
        try:
            data = retrieve(book)
            data["algorithm_sha256"] = "0" * 64
            book.custom_doc_props[PROPERTY_NAME].value = json.dumps(data)
            book.save(self.report)
        finally:
            book.close()
        result = replay(self.report, self.files, self.thresholds)
        self.assertFalse(result["passed"])
        self.assertEqual(result["differences"], [{"где": "Паспорт", "различие": "редакция расчётного ядра"}])
