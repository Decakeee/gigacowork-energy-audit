"""Проверки публикуемых архивов, эталона и граничных случаев."""
import io
import json
from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT/"skill/scripts"), str(ROOT/"tools"), str(ROOT/"fixtures")]
import generate
from inputs import identifier, read_input
from package import build
from reconcile import run
from verify import content, score


class AuditTests(unittest.TestCase):
    def setUp(self):
        cache = tempfile.TemporaryDirectory()
        self.addCleanup(cache.cleanup)
        self.temp = Path(cache.name)
        self.files = sorted((ROOT/"fixtures/Вход").glob("*.xlsx"))

    def replacement(self, name, edit):
        path = ROOT/"fixtures/Вход"/(name+".xlsx")
        book = load_workbook(path)
        edit(book.active)
        new = self.temp/path.name
        book.save(new)
        book.close()
        self.files[self.files.index(path)] = new

    def execute(self, config=None):
        data = run(self.files, self.temp/"out", config)
        return Path(data["file"])

    def test_all_fields_and_all_sheets(self):
        result = score(self.execute())
        self.assertTrue(result["schema"])
        self.assertEqual(result["errors"], [])
        self.assertEqual(result["invented"], 0)

    def test_shuffled_layout(self):
        for f in list(self.files):
            def change(s):
                rows = list(s.values)
                s.delete_rows(1, s.max_row)
                s.title = "Выгрузка"
                for r in rows:
                    s.append(["Дополнительно", *reversed(r)])
            self.replacement(f.stem, change)
        self.files.reverse()
        self.assertEqual(score(self.execute())["errors"], [])

    def test_attachment_detection_after_title(self):
        def change(s):
            s.insert_rows(1, 3)
            s["A1"] = "Отчёт за квартал"
        self.replacement("Начисления", change)
        data = content(self.execute())
        self.assertEqual(data["Журнал решений"][1][0], 5)
        self.assertEqual(data["Реестр исключений"][1][5], "Дубль исходной строки 5")

    def test_extra_store_name_in_charges(self):
        self.replacement("Начисления", lambda s: setattr(s["O1"], "value", "Название"))
        self.assertEqual(score(self.execute())["errors"], [])

    def test_schema_errors(self):
        self.replacement("Начисления", lambda s: setattr(s["I1"], "value", "Другое поле"))
        with self.assertRaisesRegex(ValueError, "Потребление"):
            self.execute()

    def test_ambiguous_directory_and_id(self):
        self.assertEqual(identifier(" тТ_0001 "), identifier("ТТ-01"))
        self.replacement("Магазины", lambda s: s.append(["тт.1", "Другая точка"]))
        data = content(self.execute())
        self.assertEqual(data["Отклонения"][1][-1], "Неоднозначный ID магазина")

    def test_change_threshold(self):
        cfg = self.temp/"thresholds.json"
        cfg.write_text(json.dumps({"consumption_pct": 12, "net_amount_pct": 11}))
        data = content(self.execute(cfg))
        self.assertEqual(data["Отклонения"][3][-2], "В норме")
        self.assertEqual(data["Отклонения"][12][-2], "Превышение")

    def test_negative_threshold(self):
        cfg = self.temp/"thresholds.json"
        cfg.write_text('{"consumption_pct":-1,"net_amount_pct":10}')
        with self.assertRaisesRegex(ValueError, "Пороги"):
            self.execute(cfg)

    def test_three_distinct_files(self):
        with self.assertRaisesRegex(ValueError, "три разных"):
            run([self.files[0]]*3, self.temp)

    def test_duplicate_role(self):
        dup = self.temp/"вторая.xlsx"
        dup.write_bytes(self.files[0].read_bytes())
        with self.assertRaisesRegex(ValueError, "Две книги"):
            run([self.files[0], dup, self.files[1]], self.temp)

    def test_regeneration(self):
        generate.generate(self.temp)
        for path in [*self.files, ROOT/"fixtures/Эталон.xlsx"]:
            self.assertEqual(content(path), content(self.temp/path.relative_to(ROOT/"fixtures")))

    def test_packaged_skill(self):
        import subprocess
        build(self.temp)
        with ZipFile(self.temp/"01-agent.zip") as outer:
            self.assertEqual(set(outer.namelist()), {"electricity-audit.zip","system-prompt.txt","Установка.md"})
            with ZipFile(io.BytesIO(outer.read("electricity-audit.zip"))) as skill:
                self.assertIn("SKILL.md", skill.namelist())
                skill.extractall(self.temp/"unpacked")
        with ZipFile(self.temp/"02-test-data.zip") as data:
            data.extractall(self.temp/"inputs")
        out = self.temp/"from-zip"
        subprocess.run([sys.executable, str(self.temp/"unpacked/scripts/reconcile.py"), "--output-dir", str(out),
                        *map(str, (self.temp/"inputs/Вход").glob("*.xlsx"))], check=True, capture_output=True)
        self.assertEqual(score(out/"Сверка.xlsx")["errors"], [])

    def test_text_identifiers_remain_literal(self):
        self.replacement("Начисления", lambda s: setattr(s["G2"], "value", "=1+1"))
        # У формулы без кешированного значения номер документа недоступен.
        data = content(self.execute())
        self.assertEqual(data["Отклонения"][1][-2], "Требуется уточнение")


if __name__ == "__main__":
    unittest.main()
