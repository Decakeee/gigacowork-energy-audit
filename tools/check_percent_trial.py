"""Проверка платформенного случая 110% в колонке потребления по исходной и скачанной книгам."""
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


def verify_percent_trial():
    folder = ROOT / "evidence/gigacowork-percent"
    charges = folder / "Проценты.xlsx"
    actual = folder / "Сверка.xlsx"
    receipt = json.loads((folder / "receipt.json").read_bytes())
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
    times = [datetime.fromisoformat(receipt[k].replace("Z", "+00:00"))
             for k in ("submitted_utc", "clicked_utc", "downloaded_utc")]
    if (receipt["download_attempts"] != 1 or times[0] > times[1]
            or not 0 <= (times[2] - times[1]).total_seconds() <= 120
            or receipt["source_sha256"] != sha256(actual.read_bytes()).hexdigest()
            or receipt["source_bytes"] != actual.stat().st_size):
        raise ValueError("Квитанция не подтверждает скачанную книгу.")
    with tempfile.TemporaryDirectory() as temp:
        skill = Path(temp) / "skill"
        unpack(skill, ROOT / "submission/01-agent.zip")
        base = ROOT / "fixtures/Вход"
        out = Path(temp) / "расчёт"
        subprocess.run([sys.executable, "-X", "utf8", str(skill / "scripts/reconcile.py"),
                        "--output-dir", str(out), str(charges), str(base / "Нормативы.xlsx"), str(base / "Магазины.xlsx")],
                       check=True, stdout=subprocess.PIPE)
        rebuilt = out / "Сверка.xlsx"
        compare_package(actual, rebuilt)
        text = (folder / "ответ.txt").read_bytes()
        if (text.decode("utf-8") not in expected_bodies(content(rebuilt), "card").values()
                or sha256(text).hexdigest() != receipt["body_sha256"]):
            raise ValueError("Заключительный ответ расходится с шаблоном.")


if __name__ == "__main__":
    verify_percent_trial()
    print("Контроль 110% пройден. Проверены три решения, книга и полный текст ответа.")
