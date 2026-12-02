"""Целостность пачки при разделении на вкладки и повторе шапок выгрузки."""
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "skill/scripts"))
from inputs import read_input


HEADER = ["ID магазина", "Период", "Начало периода", "Конец периода", "Номер документа",
          "Тип начисления", "Потребление", "Единица измерения", "Сумма без НДС"]


def bill(doc, net=100):
    return ["М-1", "2026-03", "01.03.2026", "31.03.2026", doc, "основное", 50, "кВт·ч", net]


class WorkbookStructure(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.path = Path(temp.name) / "Выгрузка.xlsx"
        self.wb = Workbook()
        self.addCleanup(self.wb.close)
        self.main = self.wb.active
        self.main.title = "Начисления"
        self.main.append(HEADER)
        self.main.append(bill("А1"))

    def read(self):
        self.wb.save(self.path)
        return read_input(self.path)

    def test_partial_sheet_with_data_is_not_silently_discarded(self):
        extra = self.wb.create_sheet("Архив за апрель")
        extra.sheet_state = "hidden"
        extra.append(["Документы следующего периода"])
        extra.append(HEADER[:-1] + ["Итого с НДС"])
        extra.append(bill("Б1", 900))
        with self.assertRaises(ValueError) as caught:
            self.read()
        message = str(caught.exception)
        for expected in [self.path.name, "Архив за апрель", "(скрыт)", "шапка в строке 2",
                         "Сумма без НДС", "данные (строка 3)"]:
            self.assertIn(expected, message)

    def test_changed_incomplete_header_never_reads_gross_under_old_map(self):
        self.main.append(HEADER[:-1] + ["Сумма с НДС"])
        self.main.append(bill("А2", 9000))
        with self.assertRaisesRegex(ValueError, "шапка в строке 3.*Сумма без НДС"):
            self.read()

    def test_partial_first_page_cannot_be_skipped_before_complete_table(self):
        self.main.insert_rows(1, 2)
        for col, value in enumerate(HEADER[:-1] + ["НДС"], 1):
            self.main.cell(1, col, value)
        for col, value in enumerate(bill("А0"), 1):
            self.main.cell(2, col, value)
        with self.assertRaisesRegex(ValueError, "шапка в строке 1.*Сумма без НДС"):
            self.read()

    def test_two_nonempty_sheets_describe_both_sources_and_recovery(self):
        other = self.wb.create_sheet("Продолжение")
        other.sheet_state = "veryHidden"
        other.append(["Лист второй"])
        other.append(HEADER)
        other.append(bill("А2"))
        with self.assertRaises(ValueError) as caught:
            self.read()
        for part in ["Начисления", "шапка 1", "Продолжение", "(скрыт)", "шапка 2", "объедините"]:
            self.assertIn(part, str(caught.exception))

    def test_blank_partial_and_complete_templates_do_not_hide_data(self):
        self.wb.create_sheet("Примечание").append(["Дата подготовки файла", "Автор"])
        empty = self.wb.create_sheet("Пустая форма", 0)
        empty.append(HEADER)
        empty.cell(8, 15, "Контакты для вопросов")
        other = self.wb.create_sheet("Пустая вкладка", 0)
        other.append(HEADER[:-1])
        self.wb.create_sheet("Без данных", 0)
        role, records = self.read()
        self.assertEqual(role, "charges")
        self.assertEqual([(r["doc"], r["line"], r["sheet"]) for r in records], [("А1", 2, "Начисления")])

    def test_hidden_and_filtered_rows_still_enter_the_audit(self):
        self.main.append(bill("А2"))
        self.main.append(bill("А3"))
        self.main.row_dimensions[3].hidden = True
        self.main.column_dimensions["I"].hidden = True
        self.main.auto_filter.ref = "A1:I4"
        self.main.auto_filter.add_filter_column(4, ["А1", "А3"])
        _, records = self.read()
        self.assertEqual([(r["line"], r["doc"], r["net"]) for r in records],
                         [(2, "А1", 100), (3, "А2", 100), (4, "А3", 100)])

    def test_incomplete_directory_block_reports_its_own_missing_field(self):
        self.main.append(["ID магазина", "Счётчик", "Лицевой счёт"])
        self.main.append(["М-2", "С-1", "ЛС-1"])
        with self.assertRaisesRegex(ValueError, "шапка в строке 3.*Название"):
            self.read()
