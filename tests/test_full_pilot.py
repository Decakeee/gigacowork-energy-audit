"""Полная схема пилота на книгах и ответах, полученных в личном GigaCowork."""
from datetime import datetime, timedelta
import json
from pathlib import Path
from shutil import copyfile
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
from acceptance import FULL_PLAN, datasets, prepare, review
from pilot_summary import render_summary


def write_json(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False), encoding="utf-8")


class FullPilotTests(unittest.TestCase):
    def test_receipts_books_and_reports_across_all_four_sets(self):
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp) / "полная серия"
            sets = datasets(None, full=True)
            prepare(folder, sets, full=True)
            series = ROOT / "evidence/gigacowork-delivery-h"
            plan = json.loads((folder / FULL_PLAN).read_bytes())
            self.assertEqual(len(list(folder.rglob("наблюдение.json"))), 13)
            aliases = folder / "base/run-4/Вход"
            self.assertEqual(sorted(p.name for p in aliases.iterdir()), ["Магазины.xlsx", "Нормативы.xlsx", "Сверка.xlsx"])
            self.assertEqual((aliases / "Сверка.xlsx").read_bytes(), (sets["base"] / "Вход/Начисления.xlsx").read_bytes())

            # Для архивных задач используем момент регистрации соответствующего архивного плана.
            plan["recorded_utc"] = json.loads((series / "plan.json").read_bytes())["recorded_utc"]
            write_json(folder / FULL_PLAN, plan)
            replies = json.loads((series / "replies.json").read_bytes())["runs"]
            by_task = {(r["dataset"], r["run"]): r for r in replies}
            for r in json.loads((series / "collection.json").read_bytes()):
                group, n = r["dataset"], r["run"]
                reply = by_task[group, n]
                task = folder / group / f"run-{n}"
                source = series / group / f"run-{n}" / "Сверка.xlsx"
                copyfile(source, task / "Сверка.xlsx")
                inputs = aliases if (group, n) == ("base", 4) else sets[group] / "Вход"
                form = json.loads((task / "наблюдение.json").read_bytes())
                # Время готовности в тестовой форме получаем из видимой длительности.
                start = datetime.fromisoformat(r["submitted_utc"].replace("Z", "+00:00"))
                ready = start + timedelta(seconds=reply["seconds"])
                form.update(task_id=r["task_sha256"], sent_at=start.isoformat(), file_ready_at=ready.isoformat(),
                            input_text="", attachment_names=[p.name for p in inputs.iterdir()],
                            agent_selected=True, downloaded_from_chat=True, attachment_card=reply["attachment_card"],
                            first_response_card=reply["first_response_card"], confirmation_count=reply["confirmation_count"],
                            download_attempts=r["download_attempts"], first_click_downloaded=r["first_click_downloaded"])
                write_json(task / "наблюдение.json", form)
                write_json(task / "квитанция.json", dict(r, task_id=r["task_sha256"]))
                (task / "ответ.txt").write_bytes(reply["reply"].encode())
            report = review(folder, sets, full=True)
            self.assertTrue(report["technical_pass"], {k: [r["errors"] for r in g["runs"]] for k, g in report["groups"].items()})
            self.assertEqual(sum(len(g["runs"]) for g in report["groups"].values()), 13)
            summary = render_summary(report)
            self.assertIn("| **Всего** | 13/13 | 13/13 | 13/13 | 13/13 | 13/13 |", summary)
            self.assertIn("Медиана — 28 с, максимум — 36 с", summary)
            self.assertNotIn("## Замечания", summary)

            (aliases / "Сверка.xlsx").write_bytes(b"other")
            (folder / "winter/run-3/Сверка.xlsx").unlink()
            report = review(folder, sets, full=True)
            self.assertFalse(report["technical_pass"])
            self.assertTrue(report["groups"]["monthly"]["passed"])
            self.assertFalse(report["groups"]["winter"]["passed"])
            last = report["groups"]["base"]["runs"][-1]
            self.assertTrue(last["receipt_passed"])
            self.assertTrue(any("байты входов" in reason for reason in last["errors"]))
            summary = render_summary(report)
            self.assertIn("| **Всего** | 11/13 | 12/13 | 13/13 | 12/13 | 13/13 |", summary)
            self.assertIn("base/run-4", summary)
            self.assertIn("winter/run-3", summary)

    def test_partial_observations_and_time_boundary_in_summary(self):
        runs = [{"seconds": 60.000001, "errors": ["Превышение времени"]},
                {"seconds": None, "download_attempts": 1, "first_click_downloaded": True, "errors": ["Нет квитанции"]}]
        report = {"technical_pass": False, "plan_errors": ["Другой архив"],
                  "groups": {"blind": {"dataset_errors": [], "consistent": False, "runs": runs}}}
        text = render_summary(report)
        self.assertIn("| Закрытый набор | 0/2 | 0/2 | 0/2 | 0/2 | 0/2 |", text)
        self.assertIn("для 1 из 2 задач", text)
        self.assertIn("максимум — 60,000001 с", text)
        self.assertIn("Другой архив", text)
        runs[0]["seconds"] = None
        self.assertIn("измерений времени пока нет", render_summary(report))

    def test_missing_plan_or_different_package_is_reported(self):
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp) / "пилот"
            sets = datasets(None, full=True)
            prepare(folder, sets, full=True)
            path = folder / FULL_PLAN
            plan = json.loads(path.read_bytes())
            plan["agent_zip_sha256"] = "0" * 64
            write_json(path, plan)
            self.assertTrue(review(folder, sets, full=True)["plan_errors"])
            path.unlink()
            self.assertTrue(review(folder, sets, full=True)["plan_errors"])
