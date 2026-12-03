"""Контроль дословного ответа, отдельной карточки и происхождения книги при переименованном входе."""
from hashlib import sha256
from pathlib import Path
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
from check_downloads import DATASETS, click_outcome, delivery_outcome, inspect_reply, replay_inputs
from exact_reply import exact_body, expected_bodies
from verify import content


class ExactReplyTests(unittest.TestCase):
    def setUp(self):
        self.sheets = content(ROOT / "fixtures/Эталон.xlsx")
        self.base = expected_bodies(self.sheets, "card")["compare_plan/verify_source"]

    def test_six_variants_on_four_independent_reference_workbooks(self):
        # Отпечатки разрешённого ответа compare_plan/verify_source зафиксированы до серии v1.6.
        pins = {"base": "7894a297c39bf7488aed7b43ffcf50314001dcf0f5fb9652b6808a9db62b03fd",
                "stores": "795696c4c12b4c3ade2c376a8790cda4102c18640365b5da6946c945ef1925c9",
                "monthly": "c0a3ea1e34933abfac57fe07c179e8fe8040e4571a604e288841c881ece50ec0",
                "winter": "a54eee872ebc854e5f9bc541c4ed0ca71d03715415372383bceb0815f1b2b8ae"}
        for dataset, folder in DATASETS.items():
            sheets = content(ROOT / "fixtures" / folder / "Эталон.xlsx")
            bodies = expected_bodies(sheets, "card")
            self.assertEqual(len(set(bodies.values())), 6)
            self.assertEqual(sha256(bodies["compare_plan/verify_source"].encode()).hexdigest(), pins[dataset])
            for name, body in bodies.items():
                with self.subTest(dataset=dataset, variant=name):
                    self.assertEqual(exact_body(body, sheets, "card")["matched_variant"], name)

    def test_counters_can_match_while_punctuation_whitespace_or_additional_statement_is_wrong(self):
        mutations = [" " + self.base, self.base + "\n", self.base.replace("\n\n", "\r\n\r\n"),
                     self.base.replace("\n\n", "\n", 1), self.base.replace("исходную строку", "первичную строку"),
                     self.base.replace("Проверено", "проверено"), self.base.replace("руб.", "рублей"),
                     self.base + "\n\nОтклонений больше нет.", self.base + "\n\n[Сверка.xlsx](Сверка.xlsx)",
                     self.base + "\nСверка-" + "0" * 32 + ".xlsx", self.base.replace(" — ", " - ", 1)]
        for index, changed in enumerate(mutations):
            with self.subTest(index=index):
                result = exact_body(changed, self.sheets, "card")
                self.assertFalse(result["passed"])
                self.assertGreaterEqual(result["first_difference"]["character"], 1)

    def test_native_card_and_confirmations_are_measured_independently_of_exact_text(self):
        entry = {"dataset":"base", "run":1, "seconds":41, "reply":self.base,
                 "reply_sha256":sha256(self.base.encode()).hexdigest(), "attachment_card":"Сверка-" + "a"*32 + ".xlsx",
                 "first_response_card":True, "confirmation_count":0}
        for field, value, retrieval, first, clean in (
                ("seconds", 40, "task_card", True, True), ("attachment_card", None, "task_card", False, True),
                ("attachment_card", "Сверка.xlsx", "task_card", False, True),
                ("first_response_card", False, "recovered_after_followup", False, True),
                ("first_response_card", True, "unavailable", False, True),
                ("confirmation_count", 1, "task_card", True, False), ("confirmation_count", None, "task_card", True, False)):
            with self.subTest(field=field, value=value, retrieval=retrieval):
                result = inspect_reply(dict(entry, **{field:value}), self.sheets)
                self.assertTrue(result["exact_body"]["passed"])
                state = delivery_outcome(result, retrieval)
                self.assertEqual((state["first_card_download"], state["without_confirmation"],
                                  state["direct_without_confirmation"]), (first, clean, first and clean))
        with self.assertRaises(ValueError):
            inspect_reply(dict(entry, confirmation_count=False), self.sheets)

    def test_changed_input_name_preserves_bytes_and_rejects_case_or_directory_collisions(self):
        fixture = ROOT / "fixtures"
        aliases = {p.name:p.name for p in (fixture/"Вход").glob("*.xlsx")}
        aliases["Начисления.xlsx"] = "Сверка.xlsx"
        with tempfile.TemporaryDirectory() as temp:
            target = Path(temp)
            files = replay_inputs(fixture, {"inputs":aliases}, target/"good")
            copy = next(p for p in files if p.name == "Сверка.xlsx")
            self.assertEqual(copy.read_bytes(), (fixture/"Вход/Начисления.xlsx").read_bytes())
            for i, bad in enumerate(("../Сверка.xlsx", "МАГАЗИНЫ.xlsx", "C:\\Сверка.xlsx", "button.txt")):
                with self.subTest(filename=bad), self.assertRaises(ValueError):
                    replay_inputs(fixture, {"inputs":dict(aliases, **{"Начисления.xlsx":bad})}, target/str(i))

    def test_second_click_can_deliver_the_original_card_after_maintenance(self):
        for attempts, outcome, retrieval in ((2, False, "task_card"), (1, True, "task_card"), (0, None, "unavailable")):
            result = click_outcome({"download_attempts":attempts, "first_click_downloaded":outcome,"retrieval":retrieval})
            self.assertIs(result["first_click_downloaded"], outcome)
        for attempts, outcome, retrieval in ((2, True, "unavailable"), (1, False, "task_card"), (False, None, "unavailable"),
                                             (0, False, "unavailable"), (0, True, "unavailable")):
            with self.subTest(attempts=attempts, outcome=outcome, retrieval=retrieval), self.assertRaises(ValueError):
                click_outcome({"download_attempts":attempts, "first_click_downloaded":outcome,"retrieval":retrieval})

    def test_interrupted_observation_cannot_confirm_download(self):
        unknown = dict(download_attempts=None, first_click_downloaded=None,
                       retrieval="unavailable", observation_lost=True)
        self.assertIsNone(click_outcome(unknown)["download_attempts"])
        for change in ({"first_click_downloaded": True}, {"retrieval": "task_card"}, {"observation_lost": False}):
            with self.subTest(change=change), self.assertRaises(ValueError):
                click_outcome(dict(unknown, **change))
