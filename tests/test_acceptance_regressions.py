"""Подмена сохранённых результатов. Правильный Excel и верные общие итоги недостаточны."""
import json
from datetime import date
from pathlib import Path
from shutil import copyfile, copytree
import sys
import tempfile
import unittest

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
from chat_audit import reply_errors
from acceptance import MANIFEST, prepare, review
from check_delivery_trial import verify_trial
from verify import content, passes_workbook, score, verify


class AcceptanceRegressionTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.work = Path(tmp.name)
        self.gold = ROOT / "fixtures/Эталон.xlsx"

    def altered_book(self, change):
        candidate = self.work / "Сверка.xlsx"
        book = load_workbook(self.gold)
        try:
            change(book)
            book.save(candidate)
        finally:
            book.close()
        return score(candidate, self.gold)

    def test_substituted_source_line_invalidates_schema(self):
        def duplicate(book):
            page = book["Журнал решений"]
            page["A3"] = page["A2"].value
        result = self.altered_book(duplicate)
        self.assertAlmostEqual(result["accuracy"], 27/28)
        self.assertFalse(passes_workbook(result))
        self.assertTrue(any("исходные строки" in msg for msg in result["schema_errors"]))

    def test_hidden_table_and_changed_display_units_fail_even_when_values_match(self):
        def changed(book):
            book["Реестр исключений"].sheet_state = "veryHidden"
            sheet = book["Отклонения"]
            sheet.row_dimensions[4].hidden = True
            sheet.column_dimensions.group("K", "M", hidden=True)
            sheet["D2"].number_format = "0%"
            sheet["I2"].number_format = '0.00"%"'
        result = self.altered_book(changed)
        self.assertEqual(result["exact"], result["total"])
        self.assertFalse(passes_workbook(result))
        for part in ("Реестр исключений", "строка 4", "K–M", "Отклонения!D2", "Отклонения!I2"):
            self.assertTrue(any(part in message for message in result["schema_errors"]), part)

    def test_alternative_formats_and_hidden_unused_columns_are_allowed(self):
        def allowed(book):
            sheet = book["Отклонения"]
            sheet["D2"].number_format = '#,##0.000" руб. (без %)"'
            sheet["I2"].number_format = '[Green]0.0%;[Red](0.0%);0%'
            sheet.column_dimensions.group("N", "Q", hidden=True)
            sheet.row_dimensions[400].hidden = True
        self.assertTrue(passes_workbook(self.altered_book(allowed)))

    def test_blanks_in_register_and_ledger_count_as_invented(self):
        def fill_periods(book):
            for sheet, column in (("Журнал решений", 4), ("Реестр исключений", 3)):
                for row in list(book[sheet].rows)[1:]:
                    if row[column - 1].value is None:
                        row[column - 1].value = "2024-01"
                        break
        result = self.altered_book(fill_periods)
        self.assertEqual(result["invented"], 2)
        self.assertFalse(passes_workbook(result))

    def test_uncached_formula_is_not_an_empty_cell(self):
        def fill_blank(book):
            page = book["Отклонения"]
            row = next(r for r in list(page.rows)[1:] if r[4].value is None)
            row[4].value = "=100+50"
        result = self.altered_book(fill_blank)
        self.assertEqual(result["invented"], 1)
        self.assertFalse(passes_workbook(result))
        self.assertIn("Норматив, кВт·ч", result["errors"][0][2])
        diff = result["cell_differences"][0]
        self.assertEqual((diff["sheet"], diff["cell"], diff["formula"]), ("Отклонения", "E" + str(result["errors"][0][1]), "=100+50"))
        self.assertIsNone(diff["expected"])
        self.assertIsNone(diff["actual"])

    def test_diagnostics_include_source_and_limit_examples_without_losing_totals(self):
        def change_rules(book):
            for row in list(book["Журнал решений"].rows)[1:]:
                row[4].value = 99
        result = self.altered_book(change_rules)
        first = result["cell_differences"][0]
        self.assertEqual((first["cell"], first["source_line"], first["field"], first["actual"]), ("E2", 2, "Правило", 99))
        self.assertNotEqual(first["expected"], first["actual"])
        self.assertEqual((len(result["cell_differences"]), result["mismatched_cells"]), (25, 28))

    def test_release_requires_predeclared_gold_for_every_run(self):
        original = ROOT / "evidence/gigacowork-delivery-g"
        package = ROOT / "submission/01-agent.zip"
        copyfile(original / "collection.json", self.work / "collection.json")
        with self.assertRaisesRegex(ValueError, "исходный план"):
            verify_trial(self.work, package, require_all=True)
        plan = json.loads((original / "plan.json").read_bytes())
        plan["slots"][-1]["gold_sha256"] = "0" * 64
        (self.work / "plan.json").write_text(json.dumps(plan), encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "base/4.*эталона"):
            verify_trial(self.work, package, require_all=True)

    def test_all_fields_metric_includes_errors_only_found_in_other_sheets(self):
        def change_different_rows(book):
            ledger, registry = book["Журнал решений"], book["Реестр исключений"]
            ledger["E2"] = 99
            registry["G2"] = "Неверное действие"
            self.assertNotEqual(ledger["A2"].value, registry["A2"].value)
        result = self.altered_book(change_different_rows)
        self.assertEqual(result["exact"], result["total"] - 2)
        self.assertEqual(len(result["source_lines_with_errors"]), 2)

    def test_strict_traceability_even_above_quality_threshold(self):
        def remove_explanation(book):
            for sheet, column in (("Журнал решений", 7), ("Отклонения", 13)):
                book[sheet].cell(2, column).value = None
        result = self.altered_book(remove_explanation)
        self.assertGreater(result["accuracy"], .95)
        self.assertFalse(result["schema"])
        self.assertTrue(any("основание" in msg for msg in result["schema_errors"]))

    def test_dates_and_iso_strings_have_different_fingerprints(self):
        def replace_date(book):
            cell = book["Отклонения"]["B2"]
            cell.value = cell.value.isoformat()
            cell.number_format = "General"
        original = score(self.gold, self.gold)
        result = self.altered_book(replace_date)
        self.assertNotEqual(original["sha256"], result["sha256"])

    def test_archived_gigachat_series_and_tampered_final_reply(self):
        source = ROOT / "evidence/gigachat/base"
        for i in range(1, 4):
            target = self.work / f"run-{i}"
            target.mkdir()
            for name in ("Сверка.xlsx", "run.json"):
                copyfile(source / f"run-{i}" / name, target / name)
        metrics = self.work / "метрики.json"
        self.assertTrue(verify(self.work, True, metrics, self.gold.parent))
        file = self.work / "run-2/run.json"
        log = json.loads(file.read_text(encoding="utf-8"))
        log["event"]["text"] = "подсказка оператора"
        log["seconds"] = -0.5
        log["reply"] = log["reply"].replace("Превышений: 5", "Превышений: 50")
        file.write_text(json.dumps(log), encoding="utf-8")
        self.assertFalse(verify(self.work, True, metrics, self.gold.parent))
        series = json.loads(metrics.read_text(encoding="utf-8"))
        errors = series["runs"][1]["observation_errors"]
        self.assertEqual(len(errors), 4)
        self.assertTrue(any("разрешённых вариантов" in e for e in errors))
        self.assertTrue(series["consistent"])

    def test_notification_rejects_extra_docs_wrong_reason_and_registry_counts(self):
        source = ROOT / "evidence/gigachat/base/run-1/run.json"
        reply = json.loads(source.read_text(encoding="utf-8"))["reply"]
        mutations = [
            ("Э-013, Э-027.", "Э-013, Э-027, ЧУЖОЙ."),
            ("Нет норматива — 2", "Нет норматива — 7"),
            ("В реестре 15 строк", "В реестре 1 строк"),
        ]
        sheets = content(self.gold)
        for before, after in mutations:
            with self.subTest(before=before):
                self.assertIn(before, reply)
                self.assertEqual(len(reply_errors(reply.replace(before, after), sheets)), 1)

    def test_blind_pilot_detects_replaced_input_or_oracle_with_same_names(self):
        private = self.work / "закрытый набор"
        copytree(self.gold.parent / "Вход", private / "Вход")
        copyfile(self.gold, private / "Эталон.xlsx")
        folder = self.work / "наблюдения"
        sets = {"blind": private}
        prepare(folder, sets)
        self.assertTrue(review(folder, sets)["groups"]["blind"]["dataset_unchanged"])
        for path in [next((private/"Вход").glob("*.xlsx")), private/"Эталон.xlsx"]:
            with self.subTest(path=path.name):
                original = path.read_bytes()
                # Хвост ZIP меняет файл без изменения содержимого видимых ячеек.
                path.write_bytes(original + b"changed")
                result = review(folder, sets)["groups"]["blind"]
                self.assertFalse(result["dataset_unchanged"])
                self.assertIn(path.name, result["dataset_errors"][0])
                path.write_bytes(original)
        (folder/"blind"/MANIFEST).unlink()
        # Карточки нового формата помнят, что слепок должен был существовать.
        for i in range(1, 4):
            task = folder/"blind"/f"run-{i}"
            form = json.loads((task/"наблюдение.json").read_text(encoding="utf-8"))
            form.update(task_id=f"наблюдение-{i}", input_text="", attachment_names=sorted(
                p.name for p in (private/"Вход").glob("*.xlsx")), agent_selected=True,
                downloaded_from_chat=True, sent_at="2026-01-01T10:00:00+03:00",
                file_ready_at="2026-01-01T10:00:05+03:00")
            (task/"наблюдение.json").write_text(json.dumps(form), encoding="utf-8")
            copyfile(self.gold, task/"Сверка.xlsx")
            source = ROOT/f"evidence/gigachat/base/run-{i}/run.json"
            reply = json.loads(source.read_text(encoding="utf-8"))["reply"]
            (task/"ответ.txt").write_text(reply, encoding="utf-8")
        group = review(folder, sets)["groups"]["blind"]
        self.assertFalse(group["passed"])
        self.assertTrue(all(any("слепок" in e for e in r["errors"]) for r in group["runs"]))

    def test_conflicting_duplicates_are_not_confirmed_monthly_overages(self):
        periods = [date(2026, 1, 1), date(2026, 2, 1)]
        sheets = {key: [()] for key in ("Отклонения", "Журнал решений", "Реестр исключений")}
        line = 1
        for month, repeats in zip(periods, (2, 1)):
            for idx in range(repeats + 1):
                line += 1
                status = "Исключение: дубль" if idx else "В норме"
                reason = "Месяц: сверено 1 док.; по первым строкам выше порога. Месячный итог предварительный."
                sheets["Отклонения"].append(("Т-5", month, status, reason))
                sheets["Журнал решений"].append((line, "М-7", "Т-5", month, 3 if idx else 8, status, reason))
                if idx:
                    sheets["Реестр исключений"].append((line, "Т-5", month, "М-7", status, "Дубль. Различаются поля: потребление.", "Сверить копии."))
        reply = ("Проверено строк: 5. В норме: 2. Превышений: 0. Исключений: 3. Требуют уточнения: 0. "
                 "Месяцев с конфликтующими копиями: 2.\nДубль документа — 3\nЧерновик уведомления. "
                 "Превышений по проверенным строкам нет. В реестре 3 строк для ручной проверки. "
                 "Месячных превышений по сверенным документам: 0; групп с неполным составом: 0. "
                 "Месячный итог предварительный. Сопоставьте расходящиеся копии с первичным документом: "
                 "Т-5 (2026-01), Т-5 (2026-02).\nСверка.xlsx")
        self.assertEqual(reply_errors(reply, sheets), [])
        for before, after in (("копиями: 2", "копиями: 3"), ("документам: 0;", "документам: 2;"),
                              ("итог предварительный", "итог подтверждён"), ("Т-5 (2026-02)", "Т-5 (2027-02)")):
            with self.subTest(before=before):
                self.assertEqual(len(reply_errors(reply.replace(before, after), sheets)), 1)


if __name__ == "__main__":
    unittest.main()
