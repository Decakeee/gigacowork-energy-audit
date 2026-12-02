"""Контрпримеры к классификации ссылки и изменению экспортированных физических книг."""
from pathlib import Path
import sys
import unittest
from zipfile import ZipFile

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"tools"))
from check_downloads import documented_sheet_changes
from compare_native import extra_file_link, series
from exact_reply import expected_bodies
from verify import content


class NativeComparisonTests(unittest.TestCase):
    def test_only_a_file_link_after_an_entire_exact_message_is_classified_as_appended(self):
        bodies=expected_bodies(content(ROOT/"fixtures/Зима/Эталон.xlsx"),"card")
        text=next(iter(bodies.values()))
        self.assertTrue(extra_file_link(text+"\n\n📎 Сверка-123.xlsx",bodies))
        self.assertFalse(extra_file_link("Файл: Сверка-123.xlsx",bodies))
        self.assertFalse(extra_file_link(text+"\n\nНет долгов.\n📎 Сверка-123.xlsx",bodies))
        self.assertFalse(extra_file_link(text,bodies))

    def test_actual_bad_headers_and_date_types_remain_recorded_failures(self):
        directory=ROOT/"evidence/gigacowork-rc1-complete"
        result,runs=series(directory,directory/"01-agent.zip")
        self.assertEqual((result["tasks"],result["workbooks"],result["workbooks_passed"],result["workbooks_failed"]),(13,13,11,2))
        self.assertFalse(runs["winter/2"]["workbook_passed"])
        self.assertFalse(runs["stores/2"]["workbook_passed"])
        self.assertTrue(runs["winter/1"]["extra_file_link_only"])
        self.assertFalse(runs["base/3"]["extra_file_link_only"])

    def test_unrelated_value_cannot_hide_behind_known_export_errors(self):
        directory=ROOT/"evidence/gigacowork-rc1-complete/winter"
        with ZipFile(directory/"run-2/Сверка.xlsx") as a, ZipFile(directory/"run-1/Сверка.xlsx") as b:
            left,right=(z.read("xl/worksheets/sheet1.xml") for z in (a,b))
        self.assertEqual(documented_sheet_changes(left,right),[{"sheet":"Отклонения","cell":"A1","change":"empty_store_header"}])
        altered=left.replace(b"<v>1100</v>",b"<v>999999</v>",1)
        self.assertNotEqual(altered,left)
        with self.assertRaises(ValueError):
            documented_sheet_changes(altered,right)
