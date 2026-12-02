"""Автономные проверки адаптера GigaChat с имитацией HTTP-ответов."""
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools"))
import gigachat_run as agent


class GigaChatTests(unittest.TestCase):
    def test_api_contract_and_three_reports(self):
        requests = []

        def fake(host, path, headers, body, context):
            requests.append(path)
            if path == "/api/v2/oauth":
                self.assertEqual(headers["Authorization"], "Basic dGVzdDprZXk=")
                self.assertEqual(body, b"scope=GIGACHAT_API_PERS")
                return {"access_token": "temporary-test-token"}
            self.assertEqual(host, "api.giga.chat")
            self.assertEqual(headers["Authorization"], "Bearer temporary-test-token")
            query = json.loads(body)
            self.assertEqual(query["model"], "GigaChat-2")
            brief = json.loads(query["messages"][1]["content"])
            self.assertEqual(set(brief), {"counts", "reasons"})
            self.assertEqual(set(brief["reasons"]), {"Даты покрывают часть календарного месяца",
                                                     "Несовпадение или неизвестность единиц", "Нет норматива"})
            reply = json.dumps({"deviations":"compare_period", "exceptions":"ask_provider"})
            return {"model": "тестовая-заглушка", "choices": [{"message": {"content": reply}}]}

        with tempfile.TemporaryDirectory() as temp, patch.object(agent, "post", side_effect=fake):
            dest = Path(temp) / "series"
            self.assertTrue(agent.series(dest, "dGVzdDprZXk=", None))
            self.assertEqual(requests, ["/api/v2/oauth", "/v1/chat/completions"] * 3)
            logs = list(dest.rglob("run.json"))
            self.assertEqual(len(logs), 3)
            for path in logs:
                text = path.read_text(encoding="utf-8")
                self.assertNotIn("temporary-test-token", text)
                self.assertNotIn("dGVzdDprZXk=", text)
                self.assertEqual(json.loads(text)["event"]["text"], "")

    def test_facts_and_free_wording(self):
        summary = {"rows":9, "normal":4, "questions":1, "exceptions":2, "exceeded":2,
                   "documents":["Д-7","Д-9"], "summary":"Итог", "notification":"Проверьте счёт.", "reasons":{"Дубль":2}}
        valid = agent.facts(summary)
        for advice in ("Сопоставьте счёт с действующим нормативом.", "Сверьте период и объём в документах поставщика.",
                       "Проверьте начисление по документу Д-7."):
            draft = dict(valid, advice={"deviations":advice,"exceptions":"Проверьте основание."}, documents=["Д-9","Д-7"])
            self.assertIn(advice, agent.chat_reply(json.dumps(draft), summary))
        for bad in ({"counts": valid["counts"] | {"exceeded":3}}, {"counts": valid["counts"] | {"questions":True}},
                    {"documents":["Д-9","Д-9"]}, {"documents":["Д-7"]}, {"reasons":{"Дубль":1}},
                    {"reasons":{"Другая причина":2}},
                    {"advice":{"deviations":"Проверьте счёт Д-99.","exceptions":"Сверьте даты."}},
                    {"advice":{"deviations":"Проверьте столбец Факт.","exceptions":"Сверьте даты."}}):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                agent.chat_reply(json.dumps(draft | bad), summary)

    def test_failure_is_recorded_separately(self):
        with tempfile.TemporaryDirectory() as temp, patch.object(agent, "token", side_effect=RuntimeError("HTTP 401")):
            dest = Path(temp) / "series"
            with self.assertRaisesRegex(RuntimeError, "401"):
                agent.series(dest, "test-only", None)
            self.assertTrue((dest / "run-1/failure.json").is_file())
            self.assertFalse((dest / "run-1/run.json").exists())
            self.assertFalse((dest / "metrics.json").exists())

    def test_bad_reply_retried_once_and_logged(self):
        def incorrect(summary, instructions, token, context, correction=""):
            return {"model":"имитация", "choices":[{"message":{"content":"{}"}}]}

        with tempfile.TemporaryDirectory() as temp, patch.object(agent, "token", return_value="тест"), \
                patch.object(agent, "explain", side_effect=incorrect) as provider:
            dest = Path(temp)/"series"
            with self.assertRaisesRegex(ValueError, "Счётчики"):
                agent.series(dest, "test-only", None)
            self.assertEqual(provider.call_count, 2)
            log = json.loads((dest/"run-1/failure.json").read_text(encoding="utf-8"))
            self.assertEqual(len(log["attempts"]), 2)
            self.assertTrue(all(a.get("validation_error") for a in log["attempts"]))

    def test_bad_key_is_not_echoed_or_sent(self):
        with patch.object(agent, "post") as send, self.assertRaises(ValueError) as error:
            agent.token("private\r\nvalue", None)
        self.assertNotIn("private", str(error.exception))
        send.assert_not_called()

    def test_network_failure_after_calculation_keeps_current_book_and_factual_reply(self):
        with tempfile.TemporaryDirectory() as temp, patch.object(agent, "token", side_effect=TimeoutError("тайм-аут")):
            dest = Path(temp) / "series"
            with self.assertRaises(TimeoutError):
                agent.series(dest, "test-only", None)
            result = dest/"run-1"
            log = json.loads((result/"failure.json").read_text(encoding="utf-8"))
            self.assertEqual(log["reply_source"], "facts_only")
            self.assertEqual((result/"Ответ.txt").read_text(encoding="utf-8"), log["reply"])
            self.assertIn("Рекомендации модели недоступны", log["reply"])
            self.assertTrue((result/"Сверка.xlsx").is_file())
            self.assertFalse((result/"run.json").exists())
