"""Сверка платформенных задач с процентами, формулами и неоднозначным периодом норматива."""
import csv
from datetime import datetime
from hashlib import sha256
import json
from pathlib import Path
import subprocess
import sys
import tempfile

from openpyxl import load_workbook

from check_downloads import compare_package
from exact_reply import expected_bodies
from harness import unpack
from verify import ROOT, content


def verify_percent_trial(folder, package):
    charges = folder / "Проценты.xlsx"
    actual = folder / "Сверка.xlsx"
    book = load_workbook(charges, read_only=True)
    try:
        page = book["Счета"]
        if (page["I1"].value != "Потребление, кВт·ч" or page["I2"].value != 1.1
                or page["I2"].number_format != "0%" or page["I3"].value != 1.1
                or "%" in page["I3"].number_format):
            raise ValueError("Исходные значения или форматы контрольной пары изменились.")
    finally:
        book.close()
    sheets = content(actual)
    expected = [("ПР-110", "Требуется уточнение"), ("ПР-КОНТРОЛЬ", "В норме"), ("ПР-ФЛАГ", "Превышение")]
    if [(r[1], r[-2]) for r in sheets["Журнал решений"][1:]] != expected:
        raise ValueError("Неверные решения по контрольным документам.")
    entries = sheets["Реестр исключений"][1:]
    if (len(entries) != 1 or entries[0][3:6] != ("ПР-110", "Требуется уточнение",
            "I2 (Потребление): процентный формат вместо абсолютной величины")):
        raise ValueError("Строка 110% требует уточнения с указанием ячейки I2.")
    base = ROOT / "fixtures/Вход"
    verify_sample(folder, package, [charges, base / "Нормативы.xlsx", base / "Магазины.xlsx"])


def verify_sample(folder, package, inputs):
    actual = folder / "Сверка.xlsx"
    receipt = json.loads((folder / "receipt.json").read_bytes())
    if folder.name != "gigacowork-percent" and receipt["agent_zip_sha256"] != sha256(package.read_bytes()).hexdigest():
        raise ValueError("Квитанция относится к другому архиву агента.")
    times = [datetime.fromisoformat(receipt[k].replace("Z", "+00:00"))
             for k in ("submitted_utc", "clicked_utc", "downloaded_utc")]
    if (receipt["download_attempts"] != 1 or times[0] > times[1]
            or not 0 <= (times[2] - times[1]).total_seconds() <= 120
            or receipt["source_sha256"] != sha256(actual.read_bytes()).hexdigest()
            or receipt["source_bytes"] != actual.stat().st_size):
        raise ValueError("Квитанция не подтверждает скачанную книгу.")
    with tempfile.TemporaryDirectory() as temp:
        skill = Path(temp) / "skill"
        unpack(skill, package)
        out = Path(temp) / "расчёт"
        subprocess.run([sys.executable, "-X", "utf8", str(skill / "scripts/reconcile.py"),
                        "--output-dir", str(out), *map(str, inputs)],
                       check=True, stdout=subprocess.PIPE)
        rebuilt = out / "Сверка.xlsx"
        compare_package(actual, rebuilt)
        text = (folder / "ответ.txt").read_bytes()
        if (text.decode("utf-8") not in expected_bodies(content(rebuilt), "card").values()
                or sha256(text).hexdigest() != receipt["body_sha256"]):
            raise ValueError("Заключительный ответ расходится с шаблоном.")


def verify_three_runs(folder, package):
    """Проверяет файлы из трёх самостоятельных задач с одной и той же тройкой входов."""
    inputs = [folder / name for name in ("Документы.xlsx", "Планы.xlsx", "Точки.xlsx")]
    tasks, cards = set(), set()
    for n in range(1, 4):
        run = folder / f"run-{n}"
        verify_sample(run, package, inputs)
        receipt = json.loads((run / "receipt.json").read_bytes())
        tasks.add(receipt["task_sha256"])
        cards.add(receipt["download_name"])
        if (receipt["first_response_card"] is not True or receipt["extra_links"] != 0
                or receipt["confirmation_count"] != 0 or not 0 < receipt["ui_seconds"] <= 60):
            raise ValueError(f"Прогон {n}: нарушены условия выдачи.")
        yield n, content(run / "Сверка.xlsx")
    if len(tasks) != 3 or len(cards) != 3:
        raise ValueError("Для каждого повтора нужна отдельная задача с собственной карточкой.")


def verify_calendar_units():
    folder = ROOT / "evidence/gigacowork-calendar-units"
    expected = json.loads((folder / "ожидания.json").read_bytes())
    for n, sheets in verify_three_runs(folder, ROOT / "evidence/v1.6.3/01-agent.zip"):
        decisions = [(r[1], r[-2]) for r in sheets["Журнал решений"][1:]]
        if decisions != list(expected.items()):
            raise ValueError(f"Прогон {n}: журнал расходится с разметкой семи счетов.")
        detail = sheets["Отклонения"]
        if ([r[2:7] for r in detail[1:3]] != [(121, 100, 110, 100, "актуальная"),
                                               (122, 100, 110, 100, "актуальная")]
                or detail[3][2] is not None or detail[5][2] is not None):
            raise ValueError("Проверьте выбор версии и единицы в колонке кВт·ч.")
        reasons = {r[3]: r[5] for r in sheets["Реестр исключений"][1:]}
        if (set(reasons) != {doc for doc, status in expected.items() if status == "Требуется уточнение"}
                or "I6" not in reasons["ПРОЦЕНТ"] or "единиц" not in reasons["МОЩНОСТЬ"]):
            raise ValueError("В реестре потеряны исключения, единицы или адрес процентной ячейки.")


def verify_priorities():
    folder = ROOT / "evidence/gigacowork-priority"
    with (folder / "разметка.tsv").open(encoding="utf-8") as tab:
        expected = [(int(r["Строка"]), r["Документ"], int(r["Правило"]), r["Статус"])
                    for r in csv.DictReader(tab, delimiter="\t")]
    for n, sheets in verify_three_runs(folder, ROOT / "submission/01-agent.zip"):
        log = sheets["Журнал решений"][1:]
        if [(r[0], r[1], r[4], r[5]) for r in log] != expected:
            raise ValueError(f"Прогон {n}: порядок правил расходится с разметкой начислений.")


def verify_controls():
    verify_calendar_units()
    verify_priorities()
    archive = ROOT / "evidence/v1.6.2/01-agent.zip"
    verify_percent_trial(ROOT / "evidence/gigacowork-percent", ROOT / "evidence/v1.6.1/01-agent.zip")
    verify_percent_trial(ROOT / "evidence/gigacowork-percent-v162", archive)
    folder = ROOT / "evidence/gigacowork-excel-issues"
    verify_sample(folder, archive, [folder / name for name in ("Документы.xlsx", "Планы.xlsx", "Точки.xlsx")])
    sheets = content(folder / "Сверка.xlsx")
    decisions = {r[1]: r[-2] for r in sheets["Журнал решений"][1:]}
    questions = [f"ПР-{i}" for i in range(1, 6)] + ["ФОРМУЛА", "ПЕРИОД"]
    expected = dict.fromkeys(questions, "Требуется уточнение")
    expected.update({"КОНТРОЛЬ": "В норме", "ФЛАГ": "Превышение"})
    registry = {r[3]: r for r in sheets["Реестр исключений"][1:]}
    if decisions != expected or set(registry) != set(questions):
        raise ValueError("Решения по девяти контрольным счетам расходятся с разметкой.")
    for i in range(1, 6):
        if not registry[f"ПР-{i}"][5].startswith(f"I{i + 1} (Потребление): процентный формат"):
            raise ValueError("Потерян адрес ячейки с процентами.")
    if ("I7" not in registry["ФОРМУЛА"][5] or "Пересчитайте" not in registry["ФОРМУЛА"][6]
            or "B4" not in registry["ПЕРИОД"][5] or "Планы.xlsx" not in registry["ПЕРИОД"][5]):
        raise ValueError("В реестре отсутствует ссылка на ошибочную формулу или период.")
    if "Процентный формат в колонке «Потребление» — 5" not in (folder / "ответ.txt").read_text(encoding="utf-8"):
        raise ValueError("Пять замечаний по потреблению должны иметь общую причину в чате.")


if __name__ == "__main__":
    verify_controls()
    print("Контроли Excel пройдены. Сверены входные книги, решения, квитанции и ответы.")
