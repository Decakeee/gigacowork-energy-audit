"""Проверки публикуемых архивов, эталона и граничных случаев."""
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT/"skill/scripts"), str(ROOT/"tools"), str(ROOT/"fixtures")]
import generate
import generate_stores
from decimal import Decimal
from inputs import identifier, number, read_input
from chat_audit import reply_errors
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

    def test_number_grouping(self):
        for raw in ("1 2","1 00 0","1234 567","12 345 67","1,2 0","1_000","1\t200","12,34.56",True):
            with self.subTest(raw=raw):
                self.assertIsNone(number(raw))
        for raw in ("1 200,50","1\u00a0200.50","1\u202f200,5",1200.5):
            self.assertEqual(number(raw), Decimal("1200.5"))
        self.assertEqual(number("-1 000 200,50"), Decimal("-1000200.5"))
        self.assertEqual(number("1.2e3"), Decimal("1200"))

    def test_second_set_and_swapped_store(self):
        fixture = ROOT/"fixtures/Магазины"
        generate_stores.generate(self.temp/"source")
        for path in fixture.rglob("*.xlsx"):
            self.assertEqual(content(path), content(self.temp/"source"/path.relative_to(fixture)))
        self.files = sorted((self.temp/"source/Вход").glob("*.xlsx"))
        self.assertEqual(score(self.execute(), fixture/"Эталон.xlsx")["errors"], [])
        # Подменяем связь магазина с планом только у пары апрельских записей.
        path = self.temp/"source/Вход/Планы.xlsx"
        book = load_workbook(path)
        page = book.active
        columns = {cell.value:cell.column for cell in page[1]}
        for row in list(page.rows)[1:]:
            period = row[columns["Период (месяц)"]-1].value
            store = row[columns["ID магазина"]-1]
            if period.month == 4 and store.value in ("м_1","м_2"):
                store.value = "м_2" if store.value == "м_1" else "м_1"
        book.save(path)
        book.close()
        errors = score(self.execute(), fixture/"Эталон.xlsx")["errors"]
        statuses = {row for sheet,row,cols in errors if sheet == "Отклонения" and "Статус" in cols}
        self.assertEqual(statuses, {2,6})

    def test_packaged_skill(self):
        installer = self.temp / "Поставка агента"
        skill = self.temp / "Установленный навык"
        datasets = self.temp / "Контрольные наборы"
        task = self.temp / "Пустая рабочая папка"
        task.mkdir()
        with ZipFile(ROOT / "submission/01-agent.zip") as outer:
            self.assertEqual(set(outer.namelist()), {"electricity-audit.zip", "system-prompt.txt", "Установка.md"})
            outer.extractall(installer)
        with ZipFile(installer / "electricity-audit.zip") as inner:
            self.assertIn("SKILL.md", inner.namelist())
            inner.extractall(skill)
        with ZipFile(ROOT / "submission/02-test-data.zip") as data:
            self.assertCountEqual(data.namelist(), ["Вход/Магазины.xlsx", "Вход/Начисления.xlsx",
                                  "Вход/Нормативы.xlsx", "Эталон.xlsx", "generate.py"])
            data.extractall(datasets)

        # Процесс видит только установленный навык и зависимости интерпретатора.
        env = os.environ.copy()
        env.pop("PYTHONPATH", None)

        def execute_script(script, *args):
            command = [sys.executable, "-X", "utf8", str(skill / "scripts" / script), *map(str, args)]
            result = subprocess.run(command, cwd=task, env=env, encoding="utf-8", capture_output=True)
            self.assertEqual(result.returncode, 0, result.stderr)
            return result.stdout

        for name in ("Магазины", "Месяц"):
            shutil.copytree(ROOT / "fixtures" / name / "Вход", datasets / name / "Вход")
            shutil.copyfile(ROOT / "fixtures" / name / "Эталон.xlsx", datasets / name / "Эталон.xlsx")
        for folder in (datasets, datasets / "Магазины", datasets / "Месяц"):
            with self.subTest(dataset=folder.name):
                out = Path("Готовые отчёты") / folder.name
                inputs = [os.path.relpath(f, task) for f in sorted((folder / "Вход").glob("*.xlsx"))]
                stdout = execute_script("reconcile.py", "--save-summary", "--output-dir", out, *inputs)
                summary = json.loads(stdout)
                result_file = task / summary["file"]
                self.assertEqual(result_file.resolve(), (task / out / "Сверка.xlsx").resolve())
                reference = folder / "Эталон.xlsx"
                self.assertEqual(score(result_file, reference)["errors"], [])

                draft = out / "Черновик ответа.json"
                advice = {key: options[0] for key, options in summary["allowed_advice"].items()}
                payload = dict(summary["facts"], advice=advice)
                (task / draft).write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
                reply = execute_script("response.py", out / "Сверка.json", draft)
                self.assertEqual(reply_errors(reply, content(reference)), [])

    def test_text_identifiers_remain_literal(self):
        self.replacement("Начисления", lambda s: setattr(s["G2"], "value", "=1+1"))
        # У формулы без кешированного значения номер документа недоступен.
        data = content(self.execute())
        self.assertEqual(data["Отклонения"][1][-2], "Требуется уточнение")


if __name__ == "__main__":
    unittest.main()
