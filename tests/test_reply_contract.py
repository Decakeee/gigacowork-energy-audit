"""Пользовательские рекомендации ограничены решениями, доступными супервайзеру."""
import json
from pathlib import Path
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skill/scripts"))
from response import ACTIONS, chat_reply, facts


class ReplyContract(unittest.TestCase):
    def setUp(self):
        self.summary = dict(rows=2, normal=0, exceeded=1, exceptions=0, questions=1,
                            documents=["Т-1"], reasons={"Нет норматива": 1},
                            summary="Проверено две строки.", notification="Проверьте начисление.",
                            examples_registry=["Документ Т-2. Запросить норматив."])
        self.advice = {role: options[0] for role, options in ACTIONS.items()}

    def render(self, advice):
        return chat_reply(json.dumps(dict(facts(self.summary), advice=advice)), self.summary)

    def test_correct_numbers_do_not_authorize_payment_or_messages(self):
        for phrase in ("Оплатите счёт немедленно.", "Отправьте поставщику письмо.", "Переплата доказана.",
                       self.advice["deviations"] + " Согласуйте оплату."):
            with self.subTest(phrase=phrase), self.assertRaises(ValueError):
                self.render(dict(self.advice, deviations=phrase))

    def test_both_model_actions_and_evidence_reach_employee(self):
        rendered = self.render(self.advice)
        for text in [*self.advice.values(), self.summary["examples_registry"][0]]:
            self.assertIn(text, rendered)

    def test_compact_draft_uses_calculated_facts(self):
        codes = {"deviations": "compare_period", "exceptions": "verify_source"}
        visible = chat_reply(json.dumps(codes), self.summary)
        self.assertIn(self.summary["summary"], visible)
        self.assertIn(self.summary["notification"], visible)
        self.assertIn("Сверьте период и объём", visible)
        self.assertIn("Сверьте исходную строку", visible)
        for bad in (dict(codes, exceptions="approve"), dict(codes, deviations=[]), dict(codes, rows=100)):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                chat_reply(json.dumps(bad), self.summary)
