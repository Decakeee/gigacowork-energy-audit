"""Независимая сверка пользовательского текста по скачанной книге через публичную команду."""
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest


ROOT = Path(__file__).resolve().parents[1]


class CheckChatCLITests(unittest.TestCase):
    def setUp(self):
        work = tempfile.TemporaryDirectory()
        self.addCleanup(work.cleanup)
        self.workspace = Path(work.name)
        self.msg = self.workspace/"фактический ответ.txt"
        self.book = self.workspace/"Сверка-любое имя.xlsx"
        original = ROOT/"evidence/gigachat/winter/run-1"
        self.book.write_bytes((original/"Сверка.xlsx").read_bytes())
        # Эту модельную серию сохранил настоящий стенд с отдельной локальной строкой вложения.
        local = json.loads((original/"run.json").read_bytes())["reply"]
        self.body = local.removesuffix("\n\n[Сверка.xlsx](Сверка.xlsx)")
        self.assertNotEqual(local, self.body)

    def run_cli(self, text, *extra):
        self.msg.write_bytes(text.encode())
        return subprocess.run([sys.executable, "-X", "utf8", str(ROOT/"tools/check_chat.py"),
                               "--workbook", str(self.book), "--reply", str(self.msg), *map(str, extra)],
                              cwd=self.workspace, capture_output=True, encoding="utf-8",
                              env=dict(os.environ, PYTHONIOENCODING="utf-8"))

    def test_exact_and_empty_input_have_different_exit_status(self):
        good = self.run_cli(self.body)
        self.assertEqual(good.returncode, 0, good.stderr)
        self.assertTrue(json.loads(good.stdout)["passed"])
        empty = self.run_cli("")
        self.assertEqual(empty.returncode, 1, empty.stderr)
        self.assertEqual(json.loads(empty.stdout)["first_difference"]["character"], 1)

    def test_saved_copy_does_not_change_original_verdict_or_real_message(self):
        observed = self.body+"\n\n📎 Скачать книгу"
        target = self.workspace/"ответ по правилам.txt"
        changed = self.run_cli(observed, "--save-template", target)
        self.assertEqual(changed.returncode, 1, changed.stderr)
        self.assertEqual(json.loads(changed.stdout)["first_difference"]["character"], len(self.body)+1)
        self.assertEqual(self.msg.read_bytes(), observed.encode())
        self.assertEqual(target.read_bytes(), self.body.encode())

    def test_occupied_target_and_source_documents_cannot_be_overwritten(self):
        occupied = self.workspace/"уже существует.txt"
        occupied.write_bytes(b"keep")
        for path in (occupied, self.book, self.msg):
            before = path.read_bytes() if path != self.msg else self.body.encode()
            with self.subTest(path=path.name):
                result = self.run_cli(self.body, "--save-template", path)
                self.assertEqual(result.returncode, 2)
                self.assertEqual(path.read_bytes(), before)

    def test_wrong_workbook_is_rejected_without_writing_template(self):
        self.book.write_bytes((ROOT/"fixtures/Вход/Начисления.xlsx").read_bytes())
        target = self.workspace/"не создавать.txt"
        self.assertEqual(self.run_cli("", "--save-template", target).returncode, 2)
        self.assertFalse(target.exists())

    def test_windows_newlines_are_only_a_diagnostic_and_do_not_remove_trailing_lines(self):
        windows = self.body.replace("\n", "\r\n")
        for suffix, matches in (("", True), ("\r\n", False), ("\r", False), (" ", False)):
            with self.subTest(suffix=repr(suffix)):
                call = self.run_cli(windows+suffix, "--normalize-crlf")
                self.assertEqual(call.returncode, 1)
                result = json.loads(call.stdout)
                self.assertFalse(result["passed"])
                self.assertEqual(result["windows_newlines"]["passed"], matches)
