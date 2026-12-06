"""Контракт между физическими ячейками выгрузки, решениями и сохранённым отчётом."""
import csv
import sys
import tempfile
import unittest
from datetime import date
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "skill/scripts"))
sys.path.insert(0, str(ROOT / "tools"))
from inputs import ALIASES, day, energy, identifier, number, percent_format, read_input
from reconcile import run
from rules import DUP, NORMAL, OVER, QUERY

MONTH = date(2026, 1, 1)
END = date(2026, 1, 31)
BILL = ["id", "account", "meter", "period", "start", "end", "doc", "type", "qty", "unit", "net"]
NORM = ["id", "period", "norm_qty", "unit", "norm_net", "version", "since"]
STORE = ["id", "name", "account", "meter"]
NS = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def headers(keys):
    return [ALIASES[key][0] for key in keys]


def write(path, keys, data, prepare=None):
    book = Workbook()
    page = book.active
    page.title = "Выгрузка за январь"
    page.append(headers(keys))
    for row in data:
        page.append(row)
    if prepare:
        prepare(page)
    book.save(path)
    book.close()


def bill(doc="Д-1", qty=90):
    return ["ТТ-01", "00409", "С01", MONTH, MONTH, END, doc, "основное", qty, "кВт·ч", 100]


def save_formula_cache(path, address, formula, cached):
    original = BytesIO(path.read_bytes())
    with ZipFile(original) as src, ZipFile(path, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "xl/worksheets/sheet1.xml":
                sheet = ET.fromstring(data)
                cell = sheet.find(f".//s:c[@r='{address}']", NS)
                assert cell.findtext("s:f", namespaces=NS) == formula
                cell.find("s:v", NS).text = str(cached)
                data = ET.tostring(sheet, encoding="utf-8")
            dst.writestr(name, data)


class ExcelRegressions(unittest.TestCase):
    def setUp(self):
        space = tempfile.TemporaryDirectory()
        self.addCleanup(space.cleanup)
        self.root = Path(space.name)
        self.bill = self.root / "Документы.xlsx"
        self.norm = self.root / "Планы.xlsx"
        self.store = self.root / "Точки.xlsx"
        write(self.norm, NORM, [
            ["ТТ-01", MONTH, 100, "кВт·ч", 100, "старая", date(2025, 6, 1)],
            ["ТТ-01", MONTH, 110, "кВт·ч", 100, "текущая", MONTH],
        ])
        write(self.store, STORE, [["ТТ-01", "Магазин", "00409", "С01"]])

    def report(self):
        result = run([self.norm, self.bill, self.store], self.root / "выход")
        workbook = load_workbook(result["file"])
        self.addCleanup(workbook.close)
        return result, workbook

    def test_period_formats_select_correct_version_and_keep_line_decisions(self):
        rows = [bill("ГРАНИЦА", 121), bill("СВЕРХ", 122), bill("МОЩНОСТЬ"), bill("ДАТА")]
        for row, period, unit in zip(rows, ["2026/01", "01-2026", "2026.01", "2026/01"],
                                     ["kW·h", "кВт∙ч", "кВт/ч", "кВт·ч"]):
            row[3:6] = [period, "2026-01-01T00:00:00", "2026.01.31"]
            row[9] = unit
        rows[-1][5] = "2026/01/32"
        write(self.bill, BILL, rows, lambda sheet: setattr(sheet["I1"], "value", "Потребление, kW·h"))
        write(self.norm, NORM, [
            ["ТТ-01", "2026.01", 100, "кВт·ч", 100, "старая", "2025/12/01"],
            ["ТТ-01", "2026/01", 110, "kW⋅h", 100, "действующая", "2026-01-01 00:00:00"],
            ["ТТ-01", "2026/01", 999, "кВт·ч", 100, "будущая", "2026/01/02"],
        ])
        _, book = self.report()
        self.assertEqual([(r[1], r[-2]) for r in list(book["Журнал решений"].values)[1:]],
                         [("ГРАНИЦА", NORMAL), ("СВЕРХ", OVER), ("МОЩНОСТЬ", QUERY), ("ДАТА", QUERY)])
        self.assertIsNone(book["Отклонения"]["C4"].value)

    def test_date_parser_consumes_the_whole_calendar_value(self):
        for value in ("2026.01", "2026/1", "01-2026", "2026-01-31 23:59:59.123456"):
            self.assertEqual(day(value, month=True), MONTH, value)
        for value in ("2026/02/30", "2026/13", "2026.01 остаток", "2026-01-01T25:00",
                      "2026-01-01T00:00:00-03:00", "01-26", "2026/01.02"):
            self.assertIsNone(day(value, month=True), value)
        self.assertIsNone(day("2026/01"))
        self.assertEqual(day("2024/02/29"), date(2024, 2, 29))

    def test_energy_symbol_preserves_scale_and_dimension(self):
        for unit in ("kWh", "kW·h", "kW × h", "кВт∙ч", "кВт ⋅ ч"):
            self.assertTrue(energy(unit), unit)
        for unit in ("kW", "кВт", "мВт·ч", "MW·h", "кВт/ч", "kW/h", "кВт·ч/сут", "kWh%"):
            self.assertFalse(energy(unit), unit)

    def test_percentages_do_not_become_absolute_consumption_or_money(self):
        for source, keys, field, address in ((self.bill, BILL, "qty", "I2"),
                                             (self.bill, BILL, "net", "K2"),
                                             (self.norm, NORM, "norm_qty", "C3"),
                                             (self.norm, NORM, "norm_net", "E3")):
            with self.subTest(field=field):
                write(self.bill, BILL, [bill()])
                original = source.read_bytes()
                book = load_workbook(source)
                try:
                    cell = book.active[address]
                    self.assertEqual(keys[cell.column - 1], field)
                    cell.value, cell.number_format = 1.1, "0.0%"
                    book.save(source)
                finally:
                    book.close()
                summary, result = self.report()
                self.assertEqual(summary["questions"], 1)
                reason = result["Реестр исключений"]["F2"].value
                self.assertIn(address, reason)
                self.assertIn("процентный формат", reason)
                source.write_bytes(original)

    def test_percent_format_uses_the_displayed_numeric_section(self):
        for fmt, amount, expected in [('0%;0;0', 2, True), ('0%;0;0', 0, False),
                                      ('0%;0;0', -1, False), ('0" %";0', 5, False),
                                      (r'0\%', 1, False), ('[Red][>=1]0%;0', .5, False),
                                      ('[Red][>=1]0%;0', 1, True), ('0;0;0;"%"', 0, False)]:
            with self.subTest(fmt=fmt, amount=amount):
                self.assertEqual(percent_format(fmt, amount), expected)

    def test_strict_threshold_on_both_axes_before_display_rounding(self):
        rows = [bill("ГРАНИЦА", "121"), bill("ЭНЕРГИЯ", "121.0000001"), bill("РУБЛИ", "121")]
        for row, money in zip(rows, ["110", "110", "110.0000001"]):
            row[BILL.index("net")] = money
        write(self.bill, BILL, rows)
        _, book = self.report()
        decisions = [(r[1], r[-2]) for r in list(book["Журнал решений"].values)[1:]]
        self.assertEqual(decisions, [("ГРАНИЦА", NORMAL), ("ЭНЕРГИЯ", OVER), ("РУБЛИ", OVER)])

    def test_percent_issue_points_to_reordered_column_on_nonactive_sheet(self):
        # Отчёт должен указать физическую ячейку даже за титульным листом и преамбулой.
        order = ["doc", "qty", "unit", "net", "start", "end", "type", "period", "id", "account", "meter"]
        row = dict(zip(BILL, bill("ФОРМАТ", 1.1)))
        def layout(page):
            page.insert_rows(1, 2)
            page["A1"] = "Начисления за январь"
            page["B4"].number_format = "0%"
            page.parent.create_sheet("Обложка", 0)["A1"] = "Отчёт за январь"
            page.parent.active = 0
        write(self.bill, order, [[row[key] for key in order]], layout)
        _, book = self.report()
        entry = list(book["Реестр исключений"].values)[1]
        self.assertEqual(entry[3:6], ("ФОРМАТ", QUERY, "B4 (Потребление): процентный формат вместо абсолютной величины"))

    def test_stale_dimensions_and_late_header(self):
        def preamble(page):
            page.insert_rows(1, 40)
            page["A1"] = "Выгрузка финансового отдела"
        write(self.bill, BILL, [bill(), bill("Д-2")], preamble)
        broken_dimension = self.root / "исходные-строки.xlsx"
        with ZipFile(self.bill) as src, ZipFile(broken_dimension, "w") as dst:
            for name in src.namelist():
                data = src.read(name)
                if name == "xl/worksheets/sheet1.xml":
                    sheet = ET.fromstring(data)
                    sheet.find("s:dimension", NS).set("ref", "A1:A1")
                    data = ET.tostring(sheet, encoding="utf-8")
                dst.writestr(name, data)
        role, records = read_input(broken_dimension)
        self.assertEqual(role, "charges")
        self.assertEqual([r["line"] for r in records], [42, 43])

    def test_repeated_header_can_reorder_columns_and_metadata_is_not_a_bill(self):
        def next_page(page):
            page.cell(3, 17, "Служебное примечание для оператора")
            page.append(headers(BILL[::-1]))
            page.append(bill("Д-2")[::-1])
        write(self.bill, BILL, [bill()], next_page)
        result, book = self.report()
        self.assertEqual((result["rows"], result["normal"]), (2, 2))
        self.assertEqual([(r[0], r[1]) for r in list(book["Журнал решений"].values)[1:]], [(2, "Д-1"), (5, "Д-2")])

    def test_number_format_is_part_of_document_and_account(self):
        def codes(page):
            page["B2"] = 409
            page["B2"].number_format = "00000"
            page["G2"].number_format = '"Д-"0000'
        write(self.bill, BILL, [bill(123), bill("Д-0123")], codes)
        result, book = self.report()
        self.assertEqual(result["normal"], 1)
        log = book["Журнал решений"]
        self.assertEqual((log["B2"].value, log["B2"].data_type), ("Д-0123", "s"))
        self.assertEqual(log["F3"].value, DUP)
        self.assertIn("строки 2", log["G3"].value)

    def test_error_and_ambiguous_code_routed_to_review(self):
        def bad_codes(page):
            page["C3"] = 1234567890123456
            page["B4"] = 409
            page["B4"].number_format = "0.00"
        write(self.bill, BILL, [bill("#N/A"), bill("Д-2"), bill("Д-3")], bad_codes)
        _, book = self.report()
        log = book["Журнал решений"]
        self.assertEqual([log.cell(i, 6).value for i in (2, 3, 4)], [QUERY] * 3)
        for line, text in [(2, "G2 (Номер документа): ошибка Excel #N/A"), (3, "длиннее 15 цифр"), (4, "неоднозначный числовой формат")]:
            self.assertIn(text, log.cell(line, 1).comment.text)
        self.assertIsNone(log["B2"].value)

    def test_many_diagnostics_remain_attached_to_the_correct_source_and_amount(self):
        charges = [bill(f"П-{i:03}", qty=100 + i) for i in range(120)]
        for i in range(0, len(charges), 3):
            charges[i][2] = "#REF!"
        write(self.bill, BILL, charges)
        summary, book = self.report()
        self.assertEqual((summary["rows"], summary["questions"]), (120, 40))
        journal = book["Журнал решений"]
        details = book["Отклонения"]
        registry = book["Реестр исключений"]
        for i in range(len(charges)):
            line = i + 2
            trace = journal.cell(line, 1).comment.text
            self.assertIn(f"«Документы.xlsx», лист «Выгрузка за январь», строка {line}.", trace)
            self.assertNotIn(str(self.root), trace)
            self.assertEqual((journal.cell(line, 2).value, details.cell(line, 3).value),
                             (f"П-{i:03}", 100 + i))
            if i % 3 == 0:
                self.assertIn(f"C{line} (Счётчик): ошибка Excel #REF!", trace)
                self.assertEqual(registry.cell(2 + i // 3, 1).hyperlink.location,
                                 f"'Журнал решений'!A{line}")
            else:
                self.assertNotIn("#REF!", trace)

    def test_source_rows_and_internal_links_survive_excel_round_trip(self):
        write(self.bill, BILL, [bill(), bill()])
        _, book = self.report()
        log = book["Журнал решений"]
        note = log["A2"].comment.text
        self.assertIn("Начисление — «Документы.xlsx», лист «Выгрузка за январь», строка 2", note)
        self.assertIn("Магазин — «Точки.xlsx», лист «Выгрузка за январь», строка 2", note)
        self.assertIn("Норматив — «Планы.xlsx», лист «Выгрузка за январь», строка 3", note)
        self.assertIn("Версия «текущая» действует с 01.01.2026.", note)
        self.assertNotIn("Норматив —", log["A3"].comment.text)
        self.assertEqual(book["Отклонения"]["L2"].hyperlink.location, "'Журнал решений'!A2")
        self.assertEqual(book["Реестр исключений"]["A2"].hyperlink.location, "'Журнал решений'!A3")
        self.assertEqual(log["F3"].hyperlink.location, "'Отклонения'!A3")

    def test_ambiguous_rates_list_both_source_rows(self):
        write(self.bill, BILL, [bill()])
        write(self.norm, NORM, [
            ["ТТ-01", MONTH, 100, "кВт·ч", 100, "А", MONTH],
            ["ТТ-01", MONTH, 120, "кВт·ч", 100, "Б", MONTH],
        ])
        _, book = self.report()
        trace = book["Журнал решений"]["A2"].comment.text
        self.assertIn("Норматив-кандидат", trace)
        self.assertIn("строка 2", trace)
        self.assertIn("строка 3", trace)
        self.assertIsNone(book["Отклонения"]["G2"].value)

    def test_text_receipt_beginning_with_equals_is_kept_literal(self):
        def literal(page):
            page["G2"].data_type = "s"
        write(self.bill, BILL, [bill("=ВХОД-1")], literal)
        _, book = self.report()
        ref = book["Журнал решений"]["B2"]
        self.assertEqual((ref.value, ref.data_type), ("=ВХОД-1", "s"))

    def test_formula_cache_and_uncalculated_row_are_distinguished(self):
        def formulas(page):
            page["I2"] = "=45+45"
            page["I3"] = "=40+50"
        write(self.bill, BILL, [bill(), bill("Д-2")], formulas)
        # openpyxl пишет формулы без кеша. В первой строке воспроизводим
        # сохранённый результат табличного редактора, вторую оставляем исходной.
        save_formula_cache(self.bill, "I2", "45+45", 90)
        _, book = self.report()
        log = book["Журнал решений"]
        self.assertEqual((log["F2"].value, log["F3"].value), (NORMAL, QUERY))
        self.assertIn("результаты формул: I2", log["A2"].comment.text)
        self.assertIn("I3 (Потребление): у формулы нет сохранённого результата", log["A3"].comment.text)
        self.assertIsNone(book["Отклонения"]["C3"].value)

    def test_first_matching_rule_survives_unfinished_formulas(self):
        sample = ROOT / "evidence/gigacowork-priority"
        inputs = [sample / name for name in ("Документы.xlsx", "Планы.xlsx", "Точки.xlsx")]
        result = run(inputs, self.root / "выход")
        with (sample / "разметка.tsv").open(encoding="utf-8") as tab:
            expected = [(int(r["Строка"]), r["Документ"], int(r["Правило"]), r["Статус"])
                        for r in csv.DictReader(tab, delimiter="\t")]
        book = load_workbook(result["file"])
        self.addCleanup(book.close)
        log, detail = book["Журнал решений"], book["Отклонения"]
        self.assertEqual([(r[0], r[1], r[4], r[5]) for r in list(log.values)[1:]], expected)
        self.assertEqual((result["exceptions"], result["questions"], result["exceeded"]), (3, 5, 1))
        for line in range(3, 11):
            self.assertTrue(all(detail.cell(line, c).value is None for c in range(5, 12)))
            address = "I9" if line == 9 else f"K{line}"
            self.assertIn(address, log.cell(line, 1).comment.text)
        reasons = {r[0]: r[5] for r in list(book["Реестр исключений"].values)[1:]}
        for line, reason in [(6, "Нет норматива"), (7, "единиц"), (8, "K8"), (9, "I9"), (10, "Магазин не найден")]:
            self.assertIn(reason, reasons[line])

    def test_unfinished_formula_names_the_field_needed_by_the_rule(self):
        for key, address, rule in [("doc", "G2", 3), ("start", "E2", 5), ("end", "F2", 5),
                                   ("meter", "C2", 2), ("unit", "J2", 7)]:
            with self.subTest(key=key):
                def setup(page):
                    page.parent.calculation.calcCompleted = False
                    page[address] = "=1"
                write(self.bill, BILL, [bill()], setup)
                _, book = self.report()
                self.assertEqual(book["Журнал решений"]["E2"].value, rule)
                self.assertIn(address, book["Реестр исключений"]["F2"].value)
                self.assertIn("Пересчитайте", book["Реестр исключений"]["G2"].value)

    def test_explicit_incomplete_calculation_quarantines_only_formula_rows(self):
        for complete, expected in ((False, QUERY), (True, NORMAL)):
            with self.subTest(complete=complete):
                def setup(page):
                    page["I2"] = "=100+100"
                    page.parent.calculation.calcMode = "manual"
                    page.parent.calculation.calcCompleted = complete
                write(self.bill, BILL, [bill(), bill("Д-2", 140)], setup)
                save_formula_cache(self.bill, "I2", "100+100", 90)
                _, book = self.report()
                self.assertEqual([r[-2] for r in list(book["Журнал решений"].values)[1:]], [expected, OVER])
                if not complete:
                    self.assertIsNone(book["Отклонения"]["C2"].value)
                    entry = list(book["Реестр исключений"].values)[1]
                    self.assertIn("I2 (Потребление)", entry[5])
                    self.assertIn("Пересчитайте и сохраните", entry[6])

    def test_unplaced_norm_only_blocks_applicable_store_and_versions(self):
        write(self.bill, BILL, [bill(qty=150)])
        current = ["ТТ-01", MONTH, 200, "кВт·ч", 100, "А", date(2025, 12, 1)]
        for store, since, expected in (("ТТ-01", MONTH, QUERY), ("ТТ-01", None, QUERY),
                                        ("ТТ-01", date(2025, 11, 1), NORMAL),
                                        ("ТТ-01", date(2026, 2, 1), NORMAL), ("ТТ-02", MONTH, NORMAL)):
            with self.subTest(store=store, since=since):
                write(self.norm, NORM, [current, [store, "2026-01?", 100, "кВт·ч", 100, "Б", since]])
                _, book = self.report()
                self.assertEqual(book["Журнал решений"]["F2"].value, expected)
                if expected == QUERY:
                    reason = book["Реестр исключений"]["F2"].value
                    for text in (self.norm.name, "Выгрузка за январь", "B3"):
                        self.assertIn(text, reason)
                    self.assertIsNone(book["Отклонения"]["E2"].value)

    def test_unplaced_norm_without_any_valid_month_is_reported(self):
        write(self.bill, BILL, [bill()])
        write(self.norm, NORM, [["ТТ-01", None, 100, "кВт·ч", 100, "А", MONTH]])
        _, book = self.report()
        self.assertIn("B2", book["Реестр исключений"]["F2"].value)

    def test_five_percent_cells_share_one_chat_reason_and_keep_all_addresses(self):
        def percent(page):
            for i in range(2, 7):
                page[f"I{i}"].number_format = "0%"
        write(self.bill, BILL, [bill(f"П-{i}", 1.1) for i in range(5)], percent)
        result, book = self.report()
        self.assertEqual(result["reasons"], {"Процентный формат в колонке «Потребление»": 5})
        for i in range(2, 7):
            self.assertTrue(book["Реестр исключений"][f"F{i}"].value.startswith(f"I{i} ("))
        from response import factual_reply
        from exact_reply import expected_bodies
        sheets = {page.title: list(page.values) for page in book}
        body = factual_reply(result, delivery="card")
        self.assertIn(body, expected_bodies(sheets, "card", fallback=True).values())

    def test_multi_part_identifiers_do_not_merge_stores(self):
        self.assertEqual(identifier("ТТ-01-02"), identifier("тт_1.2"))
        self.assertNotEqual(identifier("ТТ-01-02"), identifier("ТТ-0102"))
        self.assertEqual(identifier(0), "0")

    def test_numeric_range_and_large_but_valid_percentage(self):
        self.assertIsNone(number("1E309"))
        self.assertIsNone(number("1E-324"))
        self.assertEqual(number("0E-9999"), Decimal(0))
        write(self.bill, BILL, [bill(qty="1E100")])
        write(self.norm, NORM, [["ТТ-01", MONTH, "1E-250", "кВт·ч", 100, "А", MONTH]])
        _, workbook = self.report()
        row = workbook["Отклонения"]
        self.assertEqual(row["L2"].value, OVER)
        percent = row["I2"]
        self.assertEqual(percent.data_type, "s")
        self.assertTrue(percent.value.endswith("%"))
        self.assertIn("диапазон", percent.comment.text)
        self.assertEqual(row["F2"].data_type, "n")

    def test_broken_charges_schema_is_not_mistaken_for_store_directory(self):
        def missing_column(page):
            page.cell(1, 9, "Черновой показатель")
            page.cell(1, 12, "Название")
        write(self.bill, BILL, [bill()], missing_column)
        with self.assertRaisesRegex(ValueError, "Потребление"):
            read_input(self.bill)
