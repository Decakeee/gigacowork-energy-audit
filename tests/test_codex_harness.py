"""Автономные проверки контракта стенда Codex и завершающего рендеринга из архива."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
import harness
from verify import score, verify


class CodexHarnessTests(unittest.TestCase):
    def test_only_aggregate_data_sent_to_model(self):
        source = {"facts": {"counts": {"rows": 1}, "documents": ["закрытый номер"],
                            "reasons": {"Нет норматива": 1}},
                  "file": "исходный файл.xlsx", "examples_registry": ["договор"]}
        self.assertEqual(harness.model_brief(source), {"counts": {"rows": 1}, "reasons": {"Нет норматива": 1}})

    def test_cli_rejects_bad_codes_and_tool_use(self):
        valid = {"deviations": "compare_period", "exceptions": "ask_provider"}
        cases = [
            ([], {"deviations": "измените платёж", "exceptions": "ask_provider"}, ValueError),
            ([], dict(valid, notes="лишнее поле"), ValueError),
            ([{"type": "item.started", "item": {"type": "command_execution"}}], valid, RuntimeError),
        ]
        for extra, response, error in cases:
            events = extra + [{"type": "item.completed",
                               "item": {"type": "agent_message", "text": json.dumps(response)}}]
            fake = subprocess.CompletedProcess([], 0, stdout="\n".join(map(json.dumps, events)))
            with self.subTest(events=events), tempfile.TemporaryDirectory() as temp:
                with patch("harness.shutil.which", return_value="codex"), patch("harness.subprocess.run", return_value=fake):
                    with self.assertRaises(error):
                        harness.choose_actions(Path(temp) / "model", "модель", {})

    def test_packaged_response_compared_with_independent_gold(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            choices = {"deviations": "compare_plan", "exceptions": "verify_source"}
            with patch("harness.choose_actions", return_value=choices) as selector:
                harness.execute(root / "task", root / "observed", "имитация для теста",
                                ROOT / "submission/01-agent.zip", ROOT / "fixtures")
            brief = selector.call_args.args[2]
            self.assertEqual(set(brief), {"counts", "reasons"})
            log = json.loads((root / "observed/run.json").read_text(encoding="utf-8"))
            self.assertEqual(log["actions"], choices)
            self.assertNotIn(str(root), json.dumps(log, ensure_ascii=False))
            self.assertIn("Черновик уведомления.", log["reply"])
            self.assertEqual(score(root / "observed/Сверка.xlsx", ROOT / "fixtures/Эталон.xlsx")["errors"], [])

    def test_timeout_keeps_workbooks_and_does_not_count_as_model_success(self):
        dataset = ROOT / "fixtures"
        with tempfile.TemporaryDirectory() as temp, patch("harness.choose_actions", side_effect=TimeoutError("модель недоступна")):
            root = Path(temp)
            for i in range(1, 4):
                result = root / f"run-{i}"
                harness.execute(root / f"task-{i}", result, "имитация для теста", None, dataset)
                log = json.loads((result / "run.json").read_text(encoding="utf-8"))
                self.assertEqual(log["reply_source"], "facts_only")
                self.assertIsNone(log["actions"])
                self.assertIn("Рекомендации модели недоступны", log["reply"])
                self.assertTrue((result / "Сверка.xlsx").is_file())
            self.assertFalse(verify(root, True, root / "metrics.json", dataset))
            harness.compact_evidence(root, root / "итоги.json", dataset)
            records = json.loads((root / "итоги.json").read_text(encoding="utf-8"))
            self.assertFalse(records["passed"])
            self.assertTrue(records["consistent"])
            self.assertTrue(all(r["exact"] == r["total"] == 28 and r["model_error"] for r in records["runs"]))
