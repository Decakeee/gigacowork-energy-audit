"""Подтверждение первого клика требует свежих полных байтов именно показанной карточки."""
from datetime import datetime, timezone
import os
from pathlib import Path
import sys
import tempfile
import time
import unittest
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools"))
from download_receipt import receipt


class DownloadReceiptTest(unittest.TestCase):
    def test_records_only_fresh_complete_workbook(self):
        card = "Сверка-" + "a" * 32 + ".xlsx"
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / card
            timestamp = time.time() - 3
            clicked = datetime.fromtimestamp(timestamp, timezone.utc)
            path.write_bytes(b"PK")
            os.utime(path, (timestamp + 0.1, timestamp + 0.1))
            self.assertIsNone(receipt(path.parent, card, clicked, 1))
            with ZipFile(path, "w") as archive:
                archive.writestr("xl/workbook.xml", "<workbook/>")
            os.utime(path, (timestamp + 0.2, timestamp + 0.2))
            self.assertEqual(receipt(path.parent, card, clicked, 1)["source_bytes"], path.stat().st_size)
            os.utime(path, (timestamp - 2, timestamp - 2))
            with self.assertRaisesRegex(ValueError, "до нажатия"):
                receipt(path.parent, card, clicked, 1)

    def test_ignores_renamed_and_late_files(self):
        card = "Сверка-" + "b" * 32 + ".xlsx"
        with tempfile.TemporaryDirectory() as tmp:
            start = time.time() - 4
            clicked = datetime.fromtimestamp(start, timezone.utc)
            path = Path(tmp) / card
            with ZipFile(path.with_name(path.stem + " (1).xlsx"), "w") as archive:
                archive.writestr("xl/workbook.xml", "<workbook/>")
            self.assertIsNone(receipt(path.parent, card, clicked, 1))
            path.write_bytes(b"data")
            self.assertIsNone(receipt(path.parent, card, clicked, 1))
