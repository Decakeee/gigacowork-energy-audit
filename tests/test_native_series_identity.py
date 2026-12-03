"""Один физический результат или одна карточка не должны засчитываться в две задачи A/B."""
from hashlib import sha256
from pathlib import Path
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools"))
from compare_native import assert_independent_series


def observation(number):
    return {"card": f"Сверка-{number:032x}.xlsx",
            "file_sha256": sha256(f"Физический файл {number}".encode()).hexdigest(),
            "reply_sha256": sha256("Одинаковая каноническая сводка".encode()).hexdigest(),
            "exact": True, "workbook_passed": True, "first_click": True}


class NativeSeriesIdentity(unittest.TestCase):
    def setUp(self):
        self.a = {"base/1": observation(1), "base/2": observation(2)}
        self.b = {"base/1": observation(3), "base/2": observation(4)}
        self.reports = {"A": ({}, self.a), "B": ({}, self.b)}

    def test_equal_expected_answers_and_slot_numbers_do_not_merge_independent_tasks(self):
        self.assertEqual(self.a["base/1"]["reply_sha256"], self.b["base/1"]["reply_sha256"])
        self.assertIsNone(assert_independent_series(self.reports))

    def test_same_card_cannot_be_reused_with_different_downloaded_files(self):
        self.b["base/2"]["card"] = self.a["base/1"]["card"]
        with self.assertRaises(ValueError):
            assert_independent_series(self.reports)

    def test_same_physical_file_cannot_be_relabelled_in_a_different_series(self):
        self.b["base/2"]["file_sha256"] = self.a["base/2"]["file_sha256"]
        with self.assertRaises(ValueError):
            assert_independent_series(self.reports)

    def test_duplicate_card_or_physical_file_within_one_series_is_detected(self):
        for field in ("card", "file_sha256"):
            with self.subTest(field=field):
                original = self.a["base/2"][field]
                self.a["base/2"][field] = self.a["base/1"][field]
                with self.assertRaises(ValueError):
                    assert_independent_series(self.reports)
                self.a["base/2"][field] = original

    def test_unavailable_cards_and_files_are_not_repeated_receipts(self):
        for tasks in (self.a, self.b):
            tasks["base/2"].update(card=None, file_sha256=None, workbook_passed=None, first_click=None)
        self.assertIsNone(assert_independent_series(self.reports))
