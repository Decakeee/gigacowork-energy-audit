"""Автономные проверки адаптера GigaChat с имитацией HTTP-ответов."""
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools"))
import gigachat_run as agent


def response(summary):
    priority = sorted(summary["reasons"], key=summary["reasons"].get, reverse=True)[:3]
    return {k: summary[k] for k in ("summary", "notification")} | {"reasons": priority}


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
            summary = json.loads(query["messages"][1]["content"])
            self.assertEqual(summary["rows"], 28)
            reply = json.dumps(response(summary), ensure_ascii=False)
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

    def test_wrong_numbers_and_reasons(self):
        summary = {"summary": "Проверено 28.", "notification": "Проверьте счёт.", "reasons": {"Дубль": 2}}
        for bad in ({"summary": "Проверено 27."}, {"reasons": ["Другая причина"]}, {"reasons": []}):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                agent.chat_reply(json.dumps(response(summary) | bad), summary)

    def test_failure_is_recorded_separately(self):
        with tempfile.TemporaryDirectory() as temp, patch.object(agent, "token", side_effect=RuntimeError("HTTP 401")):
            dest = Path(temp) / "series"
            with self.assertRaisesRegex(RuntimeError, "401"):
                agent.series(dest, "test-only", None)
            self.assertTrue((dest / "run-1/failure.json").is_file())
            self.assertFalse((dest / "run-1/run.json").exists())
            self.assertFalse((dest / "metrics.json").exists())

    def test_bad_key_is_not_echoed_or_sent(self):
        with patch.object(agent, "post") as send, self.assertRaises(ValueError) as error:
            agent.token("private\r\nvalue", None)
        self.assertNotIn("private", str(error.exception))
        send.assert_not_called()
