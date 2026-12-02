"""Проверки пути от трёх книг до текста, который клиент показывает рядом с карточкой."""
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import load_workbook
from openpyxl.comments import Comment

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "skill/scripts"
sys.path.insert(0, str(SCRIPTS))
sys.path.insert(0, str(ROOT / "tools"))
from exact_reply import exact_body, expected_bodies
from native_check import check_native_copy
from response import DELIVERIES, UNVERIFIED_COPY, check_native_template, prepare_native
from verify import content


class NativeFinalizationTests(unittest.TestCase):
    def setUp(self):
        area = tempfile.TemporaryDirectory()
        self.addCleanup(area.cleanup)
        self.root = Path(area.name)
        self.files = []
        for item in sorted((ROOT / "fixtures/Зима/Вход").glob("*.xlsx")):
            target = self.root / ("Сверка.xlsx" if item.name == "Документы.xlsx" else item.name)
            shutil.copyfile(item, target)
            self.files.append(target)
        self.gold = content(ROOT / "fixtures/Зима/Эталон.xlsx")

    def cli(self, *args, check=True):
        return subprocess.run([sys.executable, str(SCRIPTS / "response.py"), *map(str, args)],
                              env=dict(os.environ, PYTHONIOENCODING="utf-8"), capture_output=True, check=check)

    def prepare(self, *selection):
        raw = self.cli("--prepare-native", self.root, *self.files,
                       *(selection or ("--select", "compare_plan", "verify_source"))).stdout
        meta, body = raw.split(b"\n\n", 1)
        return json.loads(meta), body

    def test_winter_first_observation_rejects_appended_card_even_when_values_match(self):
        archive = json.loads((ROOT / "evidence/gigacowork-rc1-complete/replies.json").read_bytes())
        first = next(r for r in archive["runs"] if (r["dataset"], r["run"]) == ("winter", 1))
        meta, body = self.prepare()
        self.assertEqual(body, expected_bodies(self.gold, "card")["compare_plan/verify_source"].encode())
        self.assertEqual(first["reply"], body.decode() + "\n\n📎 " + first["attachment_card"])
        self.assertFalse(exact_body(first["reply"], self.gold, "card")["passed"])
        self.assertTrue(exact_body(body.decode(), self.gold, "card")["passed"])
        args = ("--present-native", self.root / meta["handoff"], "--body-sha256", meta["body_sha256"])
        published = self.root / meta["card_name"]
        shutil.copyfile(self.root / meta["template"], published)
        self.assertEqual(self.cli(*args, "--card-name", meta["card_name"], "--card-file", published).stdout, body)
        self.assertFalse(body.endswith(b"\n"))
        self.assertNotIn(b"\r", body)

    def test_prepare_preserves_inputs_and_writes_only_internal_result(self):
        snapshots = {p: p.read_bytes() for p in self.files}
        meta, body = self.prepare("--select", "compare_period", "ask_provider")
        self.assertEqual(body, expected_bodies(self.gold, "card")["compare_period/ask_provider"].encode())
        self.assertEqual(meta["body_sha256"], hashlib.sha256(body).hexdigest())
        self.assertEqual(content(self.root / meta["template"]), self.gold)
        self.assertEqual(meta["excel_args"], {"op": "write", "path": (self.root / meta["card_name"]).as_posix(),
                                             "template": (self.root / meta["template"]).as_posix(),
                                             "sheet": "Отклонения", "anchor": "A1", "rows": [["ID магазина"]]})
        self.assertEqual(snapshots, {p: p.read_bytes() for p in self.files})
        self.assertEqual(set(self.root.glob("*.xlsx")), set(self.files))
        self.assertRegex(meta["card_name"], r"^Сверка-[0-9a-f]{32}\.xlsx$")
        self.assertFalse((self.root / meta["card_name"]).exists())
        self.assertEqual(json.loads((self.root / meta["handoff"]).read_bytes()), {**meta, "body": body.decode()})
        others, _ = self.prepare("--facts-only")
        self.assertNotEqual(meta["template"], others["template"])
        self.assertNotEqual(meta["card_name"], others["card_name"])

    def test_receipt_must_match_current_card_and_digest_must_match_initial_output(self):
        meta, body = self.prepare()
        handoff = self.root / meta["handoff"]
        args = ("--present-native", handoff, "--body-sha256", meta["body_sha256"])
        for receipt, mode in (((), "failed"), (("--card-name", "Сверка.xlsx"), "failed"),
                              (("--card-name", meta["card_name"]), "failed"),
                              (("--unavailable",), "unavailable")):
            with self.subTest(receipt=receipt):
                self.assertEqual(self.cli(*args, *receipt).stdout, body + b"\n\n" + DELIVERIES[mode].encode())
        record = json.loads(handoff.read_bytes())
        record["body"] += "\n\n📎 " + meta["card_name"]
        record["body_sha256"] = hashlib.sha256(record["body"].encode()).hexdigest()
        handoff.write_bytes(json.dumps(record).encode())
        changed = self.cli(*args, "--card-name", meta["card_name"], check=False)
        self.assertNotEqual(changed.returncode, 0)
        self.assertEqual(changed.stdout, b"")

    def test_one_collision_only_renames_target_without_recomputing_input(self):
        meta, body = self.prepare()
        original_book = self.root / meta["template"]
        before = original_book.read_bytes()
        for source in self.files:
            source.rename(source.with_suffix(".locked"))
        busy = self.root / meta["card_name"]
        busy.write_bytes(b"existing file")
        args = ("--retry-native", self.root / meta["handoff"], "--body-sha256", meta["body_sha256"])
        raw_meta, same_body = self.cli(*args).stdout.split(b"\n\n", 1)
        new = json.loads(raw_meta)
        self.assertEqual(same_body, body)
        self.assertNotEqual(meta["card_name"], new["card_name"])
        new_args = dict(meta["excel_args"], path=(self.root / new["card_name"]).as_posix())
        self.assertEqual({**meta, "card_name": new["card_name"], "excel_args": new_args, "attempt": 2}, new)
        self.assertEqual(busy.read_bytes(), b"existing file")
        self.assertEqual(original_book.read_bytes(), before)
        self.assertFalse((self.root / new["card_name"]).exists())
        second = self.cli(*args, check=False)
        self.assertNotEqual(second.returncode, 0)
        self.assertEqual(second.stdout, b"")
        self.assertEqual(json.loads((self.root / new["handoff"]).read_bytes())["card_name"], new["card_name"])

    def test_invalid_inputs_never_publish_a_template_or_a_success_response(self):
        bad = self.cli("--prepare-native", self.root, self.files[0], self.files[0], self.files[1],
                       "--select", "compare_plan", "verify_source", check=False)
        self.assertNotEqual(bad.returncode, 0)
        self.assertEqual(bad.stdout, b"")
        self.assertEqual(set(self.root.iterdir()), set(self.files))
        with patch("response.check_native_template", side_effect=ValueError("Ошибка проверки листа")):
            with self.assertRaisesRegex(ValueError, "Ошибка проверки листа"):
                prepare_native(self.root, self.files, ["compare_plan", "verify_source"])
        self.assertEqual(set(self.root.iterdir()), set(self.files))

    def test_saved_headers_and_registry_size_checked_before_native_write(self):
        meta, _ = self.prepare()
        path = self.root / meta["template"]
        counts = {"rows": 28, "exceptions": 4, "questions": 9}
        check_native_template(path, counts)
        with self.assertRaisesRegex(ValueError, "Реестр исключений"):
            check_native_template(path, dict(counts, questions=8))
        book = load_workbook(path)
        book["Отклонения"]["A1"] = "Другой заголовок"
        book.save(path)
        book.close()
        with self.assertRaisesRegex(ValueError, "Отклонения"):
            check_native_template(path, counts)

    def test_issued_bytes_are_checked_before_success_and_corrupt_copy_can_be_reissued_once(self):
        meta, body = self.prepare()
        template, handoff = self.root / meta["template"], self.root / meta["handoff"]
        common = ("--body-sha256", meta["body_sha256"])
        def present(card):
            return self.cli("--present-native", handoff, *common, "--card-name", card,
                            "--card-file", self.root / card, check=False)
        def publish_changed(card, cell, value):
            book = load_workbook(template)
            book["Отклонения"][cell] = value
            book.save(self.root / card)
            book.close()
        missing = present(meta["card_name"])
        self.assertEqual((missing.returncode, missing.stdout), (3, b""))
        publish_changed(meta["card_name"], "B2", "2025-12-01")
        corrupt = present(meta["card_name"])
        self.assertEqual((corrupt.returncode, corrupt.stdout), (3, b""))
        self.assertIn("B2", corrupt.stderr.decode())
        raw, rebuilt_body = self.cli("--retry-native", handoff, *common).stdout.split(b"\n\n", 1)
        second = json.loads(raw)["card_name"]
        self.assertEqual(rebuilt_body, body)
        shutil.copyfile(template, self.root / second)
        self.assertEqual(present(second).stdout, body)
        publish_changed(second, "A1", None)
        rejected = present(second)
        self.assertEqual(rejected.stdout, body + b"\n\n" + UNVERIFIED_COPY.encode())
        self.assertNotEqual(rejected.stdout, body)

    def test_same_size_copy_is_rejected_if_a_formula_format_trace_or_manifest_changed(self):
        meta, _ = self.prepare()
        template, published = self.root / meta["template"], self.root / meta["card_name"]
        for kind in ("формула", "формат", "примечание", "ссылка", "паспорт"):
            with self.subTest(kind=kind):
                book = load_workbook(template)
                if kind == "формула":
                    book["Отклонения"]["C2"] = "=1+1"
                elif kind == "формат":
                    book["Отклонения"]["I2"].number_format = "0.00000"
                elif kind == "примечание":
                    book["Журнал решений"]["A2"].comment = Comment("Ошибочная строка", "Проверка")
                elif kind == "ссылка":
                    book["Отклонения"]["L2"].hyperlink.location = "'Журнал решений'!A100"
                else:
                    del book.custom_doc_props["EnergyAudit.Manifest.v1"]
                book.save(published)
                book.close()
                with self.assertRaises(ValueError):
                    check_native_copy(template, published)
