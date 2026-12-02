"""Выдача книги под незанятым именем и точный текст ответа вместе с отдельной карточкой."""
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "skill/scripts"
sys.path.insert(0, str(SCRIPTS))
from response import native_target


class NativeDeliveryTests(unittest.TestCase):
    def command(self, *args):
        return subprocess.run([sys.executable, str(SCRIPTS / "response.py"), *map(str, args)],
                              capture_output=True, encoding="utf-8", env=dict(os.environ, PYTHONIOENCODING="utf-8"))

    def test_native_target_uses_fresh_names_and_leaves_session_root_alone(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            one = self.command("--native-target", root)
            two = self.command("--native-target", root)
            self.assertEqual((one.returncode, two.returncode), (0, 0))
            for output in (one, two):
                self.assertRegex(output.stdout, r"^Сверка-[0-9a-f]{32}\.xlsx\n$")
            self.assertNotEqual(one.stdout, two.stdout)
            self.assertEqual(list(root.iterdir()), [])
            bad = self.command("--native-target", root / "несуществующий")
            self.assertNotEqual(bad.returncode, 0)
            self.assertEqual(bad.stdout, "")

    def test_existing_name_is_skipped_without_deletion_or_overwrite(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            busy = root / ("Сверка-" + "0" * 32 + ".xlsx")
            busy.write_bytes(b"untouched")
            with patch("response.secrets.token_hex", side_effect=["0" * 32, "1" * 32]) as random:
                self.assertEqual(native_target(root), "Сверка-" + "1" * 32 + ".xlsx")
                self.assertEqual([call.args for call in random.call_args_list], [(16,), (16,)])
            with patch("response.secrets.token_hex", return_value="0" * 32):
                with self.assertRaisesRegex(ValueError, "свободное имя"):
                    native_target(root)
            self.assertEqual(list(root.iterdir()), [busy])
            self.assertEqual(busy.read_bytes(), b"untouched")

    def test_card_text_and_delivery_failure_modes_use_real_summary_without_claiming_attachment(self):
        source = ROOT / "evidence/gigachat/stores/run-1/run.json"
        detail = json.loads(source.read_text(encoding="utf-8"))
        with tempfile.TemporaryDirectory() as tmp:
            summary = Path(tmp) / "Сверка.json"
            summary.write_text(json.dumps(detail["tool_output"]), encoding="utf-8")
            args = (summary, "--select", "compare_plan", "verify_source")
            local = self.command(*args)
            self.assertEqual(local.returncode, 0, local.stderr)
            text, link = local.stdout.rstrip("\n").rsplit("\n\n", 1)
            self.assertEqual(link, "[Сверка.xlsx](Сверка.xlsx)")
            self.assertTrue(text.startswith("Проверено строк: 25. В норме: 11. Превышений: 4. Исключений: 3."))
            card = self.command(*args, "--delivery", "card")
            self.assertEqual(card.returncode, 0, card.stderr)
            self.assertEqual(card.stdout, text + "\n")
            for mode, expected in (("unavailable", "Штатный инструмент выдачи файлов недоступен"),
                                   ("failed", "Выдача файла не подтверждена")):
                with self.subTest(mode=mode):
                    result = self.command(*args, "--delivery", mode)
                    self.assertEqual(result.returncode, 0, result.stderr)
                    facts, delivery = result.stdout.rstrip("\n").rsplit("\n\n", 1)
                    self.assertEqual(facts, text)
                    self.assertIn(expected, delivery)
                    self.assertNotIn(".xlsx", delivery)
            fallback = self.command(summary, "--facts-only", "--delivery", "card")
            self.assertEqual(fallback.returncode, 0)
            self.assertIn("Рекомендации модели недоступны", fallback.stdout)
            self.assertNotIn(".xlsx", fallback.stdout)
