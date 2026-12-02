"""Независимая переоценка архивных ответов и контролируемые искажения на копиях."""
import json
from pathlib import Path
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
from review_replies import archived_replies, digest, edited_replies, example_errors, read
from verify import content


class ReplyReviewTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.reply = read(ROOT / "evidence/gigachat/base/run-1/run.json")["reply"]
        cls.gold = content(ROOT / "fixtures/Эталон.xlsx")

    def test_controlled_changes_are_local_and_identified_separately(self):
        self.assertEqual(example_errors(self.reply, self.gold), [])
        for expected, changed in edited_replies(self.reply).items():
            with self.subTest(check=expected):
                self.assertEqual(example_errors(changed, self.gold), [expected])
        wrapped = self.reply.replace(". Энергия", ".\r\nЭнергия").replace("дни начисления", "дни\nначисления")
        self.assertEqual(example_errors(wrapped, self.gold), [])

    def test_registry_action_must_match_the_example_document(self):
        changed = self.reply.replace("Проверить дни начисления.", "Проверить повтор документа.")
        self.assertNotEqual(changed, self.reply)
        self.assertEqual(example_errors(changed, self.gold), ["registry_example"])

    def test_compact_log_cannot_substitute_last_reply_for_a_different_one(self):
        sha = digest((ROOT / "submission/01-agent.zip").read_bytes())
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            for path in (ROOT / "evidence/gigachat").glob("*/run-*/run.json"):
                new = root / path.relative_to(ROOT)
                new.parent.mkdir(parents=True, exist_ok=True)
                new.write_bytes(path.read_bytes())
            for path in ("evidence/gigachat/base/run-1/Сверка.xlsx", "fixtures/Эталон.xlsx"):
                new = root / path
                new.parent.mkdir(parents=True, exist_ok=True)
                new.write_bytes((ROOT / path).read_bytes())
            source = Path("evidence/codex/v1.5.0.json")
            logs = read(ROOT / source)
            logs["runs"][0]["reply_sha256"] = "0" * 64
            (root / source).parent.mkdir(parents=True)
            (root / source).write_text(json.dumps(logs), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "не подтверждён"):
                list(archived_replies(root, sha))
            logs = read(ROOT / source)
            logs["runs"][1]["workbook_content_sha256"] = "0" * 64
            (root / source).write_text(json.dumps(logs), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "Отпечаток книги"):
                list(archived_replies(root, sha))
