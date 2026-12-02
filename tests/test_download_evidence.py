"""Контрпримеры для проверки скрытых свойств у скачанных книг."""
from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
from check_downloads import compare_package
from verify import content


class DownloadEvidenceTests(unittest.TestCase):
    def test_invisible_metadata_and_extra_part_are_rejected_even_when_sheets_match(self):
        source = ROOT / "evidence/gigacowork/base/run-1/Сверка.xlsx"
        with tempfile.TemporaryDirectory() as tmp:
            for alteration in ("metadata", "extra"):
                with self.subTest(alteration=alteration):
                    target = Path(tmp) / (alteration + ".xlsx")
                    with ZipFile(source) as clean, ZipFile(target, "w") as changed:
                        for item in clean.infolist():
                            data = clean.read(item)
                            if alteration == "metadata" and item.filename == "docProps/core.xml":
                                data = data.replace(b"openpyxl", b"C:/Users/example/private")
                            changed.writestr(item, data)
                        if alteration == "extra":
                            changed.writestr("customXml/private.xml", "<hidden/>")
                    self.assertEqual(content(target), content(source))
                    with self.assertRaises(ValueError):
                        compare_package(target, source)
