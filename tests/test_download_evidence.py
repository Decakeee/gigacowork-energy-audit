"""Контрпримеры для проверки скрытых свойств у скачанных книг."""
from pathlib import Path
import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
from check_downloads import check_collection, check_retained_source, compare_package
from exact_reply import expected_bodies
from verify import content


class DownloadEvidenceTests(unittest.TestCase):
    def test_receipt_rejects_another_digest_even_when_dataset_and_filename_match(self):
        source=ROOT/"fixtures/Вход/Начисления.xlsx"
        digest=hashlib.sha256(source.read_bytes()).hexdigest()
        receipt={"dataset":"base","run":4,"role":"charges","original_name":source.name,"name_in_task":"Сверка.xlsx",
                 "download_name":"Сверка (1).xlsx","sha256":digest,"size_bytes":source.stat().st_size,
                 "matches_original_and_manifest":True}
        runs=[{"dataset":"base","run":4,"input_passport":{"charges":{"name":"Сверка.xlsx","sha256":digest}}}]
        with tempfile.TemporaryDirectory() as tmp:
            target=Path(tmp)
            path=target/"source-redownload.json"
            path.write_text(json.dumps(receipt),encoding="utf-8")
            self.assertEqual(check_retained_source(target,runs)["source_redownload"],receipt)
            path.write_text(json.dumps(dict(receipt,sha256="0"*64)),encoding="utf-8")
            with self.assertRaisesRegex(ValueError,"исходного вложения"):
                check_retained_source(target,runs)

    def test_platform_outage_requires_reason_and_keeps_all_thirteen_tasks_unobserved(self):
        digest=hashlib.sha256((ROOT/"evidence/v1.6.0/01-agent.zip").read_bytes()).hexdigest()
        with tempfile.TemporaryDirectory() as tmp:
            target=Path(tmp)
            source=target/"replies.json"
            browser={"agent_zip_sha256":digest,"text":"","runs":[]}
            source.write_text(json.dumps(browser),encoding="utf-8")
            with self.assertRaisesRegex(ValueError,"причину"):
                check_collection([],target,partial=True)
            browser["not_started_reason"]="Технические работы при попытке импорта."
            source.write_text(json.dumps(browser),encoding="utf-8")
            blocked=check_collection([],target,partial=True)
            self.assertFalse(blocked["complete_series"])
            self.assertEqual(len(blocked["missing_tasks"]),13)
            self.assertEqual(blocked["aggregate"]["workbooks"],0)
            self.assertEqual(blocked["reply_checks"],[])
            with self.assertRaisesRegex(ValueError,"четвёртая попытка"):
                check_collection([],target)

    def test_partial_protocol_keeps_fixed_plan_and_cannot_be_promoted_by_editing_a_flag(self):
        source = ROOT / "evidence/gigachat/base/run-1/Сверка.xlsx"
        body = expected_bodies(content(ROOT/"fixtures/Эталон.xlsx"), "card")["compare_plan/verify_source"]
        name = "Сверка-" + "0"*32 + ".xlsx"
        observation = {"dataset":"base","run":1,"retrieval":"task_card","download_name":name,
                       "downloaded_utc":"2026-01-01T10:00:04+00:00","download_attempts":1,"first_click_downloaded":True}
        run = {"dataset":"base","run":1,"reply":body,"reply_sha256":hashlib.sha256(body.encode()).hexdigest(),
               "attachment_card":name,"first_response_card":True,"confirmation_count":0,"seconds":4}
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp)
            path = target/"base/run-1/Сверка.xlsx"
            path.parent.mkdir(parents=True)
            shutil.copyfile(source, path)
            archive = hashlib.sha256((ROOT/"evidence/v1.6.0/01-agent.zip").read_bytes()).hexdigest()
            (target/"replies.json").write_text(json.dumps({"agent_zip_sha256":archive,"text":"","runs":[run]}),encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "четвёртая попытка"):
                check_collection([observation], target)
            result = check_collection([observation], target, partial=True)
            self.assertEqual((result["planned_tasks"],len(result["missing_tasks"]),result["complete_series"]),(13,12,False))
            audit = [sys.executable,"-X","utf8",str(ROOT/"tools/check_downloads.py"),"--directory",str(target)]
            (target/"downloads.json").write_text(json.dumps(result),encoding="utf-8")
            self.assertEqual(subprocess.run(audit,capture_output=True).returncode,0)
            result["complete_series"] = True
            (target/"downloads.json").write_text(json.dumps(result),encoding="utf-8")
            self.assertNotEqual(subprocess.run(audit,capture_output=True).returncode,0)

    def test_invisible_metadata_and_extra_part_are_rejected_even_when_sheets_match(self):
        # Источник этой проверки — любая штатная книга агента; доступность карточек измеряется отдельно.
        source = ROOT / "evidence/gigachat/base/run-1/Сверка.xlsx"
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
