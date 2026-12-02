"""Проверка переноса на синтетические бухгалтерские выгрузки с другой вёрсткой."""
import sys
import tempfile
import unittest
from pathlib import Path
from datetime import date

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "skill/scripts"))
from inputs import day, read_input
from reconcile import run


def save(path, rows, merge=False):
    wb = Workbook()
    ws = wb.active
    ws.title = "Выгрузка"
    for row in rows:
        ws.append(row)
    if merge:
        ws.merge_cells("B1:B2")
        ws.merge_cells("K1:K2")
        ws.merge_cells("L1:L2")
    wb.save(path)
    wb.close()


class ExternalHeaders(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.bills = self.root / "таблица1.xlsx"
        self.norms = self.root / "таблица2.xlsx"
        self.stores = self.root / "таблица3.xlsx"
        save(self.stores, [
            ["СЧЁТЧИК", "Код торговой точки", "Название", "Лицевой_счёт"],
            ["С-001", "ТТ-0007", "Седьмая точка", "00107"],
        ])
        save(self.norms, [
            ["Действует_с", "Норматив_руб", "Норматив_кВтч", "Ед.изм.", "Код ТТ", "Расчётный месяц", "Версия"],
            ["2025-11-01", 100, 1000, "кВт·ч", "тт7", "2026-01", "Январская"],
        ])
        self.single = ["код_тт", "Расчётный период", "дата_нач", "дата_кон", "НОМЕР_ДОК",
                       "Тип_начисления", "потребление\n(кВт·ч)", "ЕД_ИЗМ", "Сумма с НДС, руб.",
                       "Сумма без НДС (руб.)", "Лицевой счёт", "Счётчик"]
        self.bill = ["тт-7", "2026-01", "01.01.2026", "31.01.2026", "00701", "основное",
                     1000, "кВт·ч", 1500, 100, "00107", "С-001"]

    def run_report(self):
        result = run([self.stores, self.bills, self.norms], self.root / "результат")
        wb = load_workbook(result["file"], read_only=True, data_only=True)
        self.addCleanup(wb.close)
        return result, wb

    def test_accounting_export_with_spare_gross_amount(self):
        save(self.bills, [self.single, self.bill])
        result, wb = self.run_report()
        self.assertEqual((result["rows"], result["normal"], result["exceeded"]), (1, 1, 0))
        details = list(wb["Отклонения"].values)[1]
        self.assertEqual(details[2:7], (1000, 100, 1000, 100, "Январская"))
        self.assertEqual(list(wb["Журнал решений"].values)[1][1], "00701")

    def test_two_row_repeated_header_keeps_source_lines_and_tax_basis(self):
        upper = ["Код", "Расчётный период", "Дата", "Дата", "Номер", "Тип", "Потребление",
                 "Ед. изм.", "Сумма, руб.", "Сумма, руб.", "Лицевой счёт", "Счётчик"]
        lower = ["ТТ", None, "нач.", "кон.", "док.", "начисления", "(кВт·ч)", None,
                 "с НДС", "без НДС", None, None]
        second = list(self.bill)
        second[4], second[9] = "00702", 120
        save(self.bills, [upper, lower, self.bill, upper[::-1], lower[::-1], second[::-1]], merge=True)
        result, wb = self.run_report()
        self.assertEqual((result["normal"], result["exceeded"]), (1, 1))
        self.assertEqual([(r[0], r[1]) for r in list(wb["Журнал решений"].values)[1:]],
                         [(3, "00701"), (6, "00702")])
        self.assertEqual([r[3] for r in list(wb["Отклонения"].values)[1:]], [100, 120])

    def test_unknown_or_gross_tax_basis_is_never_used_as_net(self):
        for ambiguous in ["Сумма", "Итого к оплате", "Сумма включая НДС", "Сумма (руб.)", "Сумма без НДС, EUR"]:
            with self.subTest(header=ambiguous):
                header = list(self.single)
                header[9] = ambiguous
                save(self.bills, [header, self.bill])
                with self.assertRaisesRegex(ValueError, "Сумма без НДС"):
                    read_input(self.bills)

    def test_qualifier_row_cannot_turn_gross_into_net(self):
        header = list(self.single)
        header[9] = "Сумма без НДС"
        qualifiers = [None] * len(header)
        qualifiers[9] = "с НДС"
        save(self.bills, [header, qualifiers, self.bill])
        with self.assertRaisesRegex(ValueError, "Сумма без НДС"):
            read_input(self.bills)

    def test_equivalent_duplicate_headers_are_ambiguous(self):
        save(self.bills, [self.single + ["СУММА_БЕЗ_НДС"], self.bill + [125]])
        with self.assertRaisesRegex(ValueError, "повторяется заголовок"):
            read_input(self.bills)

    def test_formula_pass_reads_the_same_snapshot_when_disk_file_has_changed(self):
        source = list(self.bill)
        source[6] = "=200*5"
        save(self.bills, [self.single, source])
        content = self.bills.read_bytes()
        self.bills.write_bytes("другая версия файла".encode("utf-8"))
        role, records = read_input(self.bills, content=content)
        self.assertEqual(role, "charges")
        self.assertEqual((records[0]["doc"], records[0]["qty"]), ("00701", None))
        self.assertIn("G2 (Потребление): у формулы нет сохранённого результата", records[0]["cell_issues"][0])

    def test_written_month_and_ruble_norm_for_monthly_reference(self):
        save(self.norms, [
            ["Действует с", "Норматив суммы, руб.", "Норматив потребления, кВт·ч", "Ед. изм.", "Код ТТ", "Месяц", "Версия"],
            ["2025-11-01", 100, 1000, "кВт·ч", "тт7", "Январь 2026", "Январская"],
        ])
        bill = list(self.bill)
        bill[1] = "ЯНВ. 2026 г."
        save(self.bills, [self.single, bill])
        summary, book = self.run_report()
        self.assertEqual(summary["normal"], 1)
        self.assertEqual(list(book["Отклонения"].values)[1][1].date(), date(2026, 1, 1))
        for ambiguous in ("январь", "январь 26", "январь-февраль 2026", "лето 2026", "Январь 0000"):
            self.assertIsNone(day(ambiguous, month=True))
        self.assertIsNone(day("Январь 2026"))
