"""Контроль суммы месяца, идентичности реквизитов и приёмочной утилиты."""
import json
from hashlib import sha256
from pathlib import Path
import random
from shutil import copyfile
import sys
import tempfile
import unittest

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT/p) for p in ("skill/scripts","tools","fixtures")]
from acceptance import prepare, review
from generate_monthly import generate
from reconcile import run
from report import monthly_checks
from response import facts, chat_reply
from verify import content, score
from datetime import date
from decimal import Decimal


class MonthlyTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.dataset = self.root/"data"
        generate(self.dataset)
        self.inputs = sorted((self.dataset/"Вход").glob("*.xlsx"))

    def execute(self):
        return run(self.inputs, self.root/"out")

    def test_independent_month_and_identity_oracle(self):
        for p in self.dataset.rglob("*.xlsx"):
            self.assertEqual(content(p),content(ROOT/"fixtures/Месяц"/p.relative_to(self.dataset)))
        summary = self.execute()
        self.assertEqual(score(summary["file"],self.dataset/"Эталон.xlsx")["errors"],[])
        self.assertEqual([(a["store"],a["over"],a["omitted"]) for a in summary["monthly_alerts"]],
                         [("Т-1",True,0),("Т-3",True,0),("Т-4",False,5),("Т-6",True,0)])
        self.assertEqual(summary["exceeded"],1)
        self.assertEqual(summary["reasons"]["Расхождение или пропуск реквизитов"],4)
        self.assertIn("договором",summary["examples_registry"][0])

    def test_one_missing_header_routes_rows_to_review(self):
        book=load_workbook(self.dataset/"Вход/Точки.xlsx")
        page=book.active
        page.cell(1,3,"Внутренний номер")
        book.save(self.dataset/"Вход/Точки.xlsx")
        book.close()
        summary=self.execute()
        self.assertEqual(summary["normal"]+summary["exceeded"],0)
        self.assertEqual(summary["exceptions"],3)
        self.assertEqual(summary["monthly_alerts"],[])

    def test_duplicate_identity_header_blocked(self):
        path=self.dataset/"Вход/Точки.xlsx"
        book=load_workbook(path)
        book.active.cell(1,8,"Номер счётчика")
        book.save(path)
        book.close()
        with self.assertRaisesRegex(ValueError,"повторяется заголовок"):
            self.execute()

    def test_monthly_thresholds_and_order(self):
        rng=random.Random(741)
        # Независимый расчёт на целых числах. Проверяем также разные пороги и смену порядка счетов.
        for _ in range(120):
            limits=[rng.choice([0,5,10,20]),rng.choice([0,5,10,20])]
            values=[(rng.randrange(801),rng.randrange(4001)) for _ in range(rng.randint(2,6))]
            expected=sum(a for a,b in values)*100>1000*(100+limits[0]) or sum(b for a,b in values)*100>5000*(100+limits[1])
            rows=[({},["Т",date(2026,1,1),Decimal(a),Decimal(b),Decimal(1000),Decimal(5000),"В норме",""],8,"") for a,b in values]
            notes,alerts=monthly_checks(rows,limits)
            self.assertEqual(bool(alerts),expected)
            self.assertEqual((notes,alerts),monthly_checks(list(reversed(rows)),limits))

    def test_empty_platform_protocol_fails(self):
        folder=self.root/"observed"
        prepare(folder,{"blind":self.dataset})
        report=review(folder,{"blind":self.dataset})
        self.assertFalse(report["technical_pass"])
        self.assertEqual(len(report["groups"]["blind"]["runs"]),3)

    def test_platform_import_and_corrupt_evidence(self):
        folder=self.root/"observed"
        sets={"blind":self.dataset}
        prepare(folder,sets)
        summary=self.execute()
        draft={"deviations":"compare_plan","exceptions":"verify_ids"}
        reply=chat_reply(json.dumps(draft),summary,delivery="card")
        for i in range(1,4):
            target=folder/"blind"/f"run-{i}"
            copyfile(summary["file"],target/"Сверка.xlsx")
            form={"task_id":f"пример-{i}","sent_at":"2026-03-10T09:00:00+03:00",
                  "file_ready_at":"2026-03-10T09:00:03+03:00","input_text":"","attachment_names":[p.name for p in self.inputs],
                  "agent_selected":True,"downloaded_from_chat":True,"attachment_card":f"Сверка-{i:032x}.xlsx",
                  "first_response_card":True,"confirmation_count":0,"download_attempts":1,"first_click_downloaded":True}
            (target/"наблюдение.json").write_text(json.dumps(form),encoding="utf-8")
            (target/"ответ.txt").write_bytes(reply.encode())
            raw = (target / "Сверка.xlsx").read_bytes()
            receipt = {"download_name":form["attachment_card"], "task_id":form["task_id"], "source_bytes":len(raw),
                       "source_sha256":sha256(raw).hexdigest(),
                       "clicked_utc":form["file_ready_at"], "downloaded_utc":"2026-03-10T09:00:04+03:00"}
            (target/"квитанция.json").write_text(json.dumps(receipt), encoding="utf-8")
        self.assertTrue(review(folder,sets)["technical_pass"])
        def last_run():
            return review(folder, sets)["groups"]["blind"]["runs"][-1]

        (target/"ответ.txt").unlink()
        no_reply = last_run()
        self.assertIsNone(no_reply["exact_body"])
        self.assertEqual(no_reply["seconds"], 3)
        self.assertEqual(no_reply["workbook"]["accuracy"], 1)
        self.assertTrue(no_reply["receipt_passed"])
        (target/"ответ.txt").write_bytes(reply.encode())
        (target/"наблюдение.json").write_text(json.dumps(dict(form, attachment_card=f"Сверка-{1:032x}.xlsx")), encoding="utf-8")
        self.assertFalse(last_run()["unique_card"])
        (target/"наблюдение.json").write_text(json.dumps(form), encoding="utf-8")
        for modified in (dict(receipt, source_sha256="0"*64), dict(receipt, source_bytes=0),
                         dict(receipt, downloaded_utc="2026-03-10T09:03:00+03:00")):
            (target/"квитанция.json").write_text(json.dumps(modified), encoding="utf-8")
            self.assertFalse(last_run()["receipt_passed"])
        (target/"квитанция.json").write_text(json.dumps(receipt), encoding="utf-8")
        book = target / "Сверка.xlsx"
        original = book.read_bytes()
        copyfile(self.dataset / "Эталон.xlsx", book)
        substitution = review(folder, sets)["groups"]["blind"]["runs"][-1]
        self.assertEqual(substitution["workbook"]["accuracy"], 1)
        self.assertFalse(substitution["provenance_passed"])
        self.assertTrue(substitution["exact_body"]["passed"])
        book.unlink()
        missing = review(folder, sets)["groups"]["blind"]["runs"][-1]
        self.assertIsNone(missing["workbook"])
        self.assertEqual(missing["seconds"], 3)
        self.assertTrue(missing["exact_body"]["passed"])
        book.write_bytes(original)
        source = self.inputs[0]
        raw = source.read_bytes()
        source.write_bytes(raw + b"\n")
        previous_inputs = review(folder, sets)["groups"]["blind"]["runs"][-1]
        self.assertFalse(previous_inputs["provenance_passed"])
        self.assertEqual(previous_inputs["workbook"]["accuracy"], 1)
        source.write_bytes(raw)
        repeated = dict(form, download_attempts=2, first_click_downloaded=False)
        (target/"наблюдение.json").write_text(json.dumps(repeated),encoding="utf-8")
        retried = review(folder,sets)["groups"]["blind"]["runs"][-1]
        self.assertEqual(len(retried["errors"]),1)
        self.assertIn("первым кликом", retried["errors"][0])
        (target/"ответ.txt").write_bytes(reply.replace("Превышений: 1","Превышений: 10").replace("документам: 3;","документам: 0;").encode())
        form.update(task_id="пример-1", input_text="проверить")
        (target/"наблюдение.json").write_text(json.dumps(form),encoding="utf-8")
        errors=review(folder,sets)["groups"]["blind"]["runs"][-1]["errors"]
        self.assertEqual(len(errors),6)
        self.assertTrue(any("другой задаче" in e for e in errors))
