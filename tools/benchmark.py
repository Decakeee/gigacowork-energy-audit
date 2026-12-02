"""Локальный нагрузочный прогон трёх XLSX через штатную команду навыка."""
import argparse
from calendar import monthrange
from collections import Counter
from datetime import date, datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import platform
import statistics
import subprocess
import sys
import tempfile
import time

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "fixtures"))
from generate import CHARGES, NORMS, STORES

SIZES = (100, 1000, 5000)
NORMAL = "В норме"
OVER = "Превышение"
EXPECTED_BLOCK = (NORMAL, NORMAL, "Исключение: дубль", OVER, "Исключение: перерасчёт",
                  "Исключение: неполный месяц", "Требуется уточнение", NORMAL, NORMAL, NORMAL)


def new_table(name, headers):
    book = openpyxl.Workbook(write_only=True)
    sheet = book.create_sheet(name)
    sheet.append(headers)
    return book, sheet


def make_dataset(folder, size):
    """Десять начислений на один магазин-месяц, три месяца и три размера норматива."""
    bills, b = new_table("Начисления", CHARGES)
    norms, n = new_table("Нормативы", NORMS)
    stores, s = new_table("Магазины", STORES)
    for group in range(size // 10):
        store, account, meter = f"Т-{group+1:04}", f"00{group+1:05}", f"С-{group+1:04}"
        month = group % 3 + 1
        begin = date(2024, month, 1)
        end = date(2024, month, monthrange(2024, month)[1])
        s.append([store, f"Тестовая точка {group+1}", account, meter, 100, "09–18", "работает"])
        n.append([store, begin, 100 * month, "кВт·ч", 500 * month, "А", begin, "Месячный план"])
        n.append([store, begin, 900 * month, "кВт·ч", 4500 * month, "Б", begin.replace(day=2), "Будущая версия"])
        for i, qty in enumerate((40, 60, 60, 111, -3, 10, 7, 0, 110, 30)):
            qty *= month
            doc = f"Н-{group+1:04}-{1 if i == 2 else i:02}"
            b.append([store, account, meter, begin, begin.replace(day=2) if i == 5 else begin,
                      end, doc, "перерасчёт" if i == 4 else "основное", qty,
                      "кВт" if i == 6 else "кВт·ч", 5, qty * 5, qty, qty * 6])
    paths = []
    for name, book in (("Планы", norms), ("Счета", bills), ("Точки", stores)):
        path = folder / f"{name}.xlsx"
        book.save(path)
        book.close()
        paths.append(path)
    return paths


def validate(report, summary, count):
    """После остановки таймера сверяет сохранённые строки, реестр, границу и месячные сигналы."""
    groups = count // 10
    expected = {"rows": count, "normal": 5 * groups, "exceeded": groups,
                "exceptions": 3 * groups, "questions": groups}
    if {k: summary[k] for k in expected} != expected:
        raise ValueError(f"Итоги прогона не совпали с ожидаемыми {expected}.")
    alerts = summary["monthly_alerts"]
    keys = {(f"Т-{i+1:04}", f"2024-{i%3+1:02}") for i in range(groups)}
    if (len(alerts) != groups or {(a["store"], a["period"]) for a in alerts} != keys
            or any(a["over"] is not True or a["omitted"] != 3 for a in alerts)):
        raise ValueError("Разошлись состав месячных групп, подтверждённые превышения или число исключённых документов.")
    book = openpyxl.load_workbook(report, read_only=True, data_only=True)
    try:
        statuses = [r[11] for r in book["Отклонения"].iter_rows(min_row=2, values_only=True)]
        if statuses != list(EXPECTED_BLOCK) * groups:
            raise ValueError("Построчные статусы отчёта расходятся с разметкой.")
        expected_log = [(i + 2, status) for i, status in enumerate(statuses)]
        ledger = [(r[0], r[5]) for r in book["Журнал решений"].iter_rows(min_row=2, values_only=True)]
        registry = [(r[0], r[4]) for r in book["Реестр исключений"].iter_rows(min_row=2, values_only=True)]
        if ledger != expected_log or registry != [pair for pair in expected_log if pair[1] not in (NORMAL, OVER)]:
            raise ValueError("Журнал или реестр не соответствует источнику.")
    finally:
        book.close()
    return dict(statuses=dict(Counter(statuses)), monthly_groups=groups, monthly_exceeded=groups,
                groups_with_omissions=groups)


def measure(folder, size):
    folder.mkdir()
    inputs = make_dataset(folder, size)
    elapsed = []
    for index in range(1, 4):
        dest = folder / f"прогон-{index}"
        command = [sys.executable, str(ROOT / "skill/scripts/reconcile.py"),
                   "--output-dir", str(dest), *map(str, inputs)]
        started = time.perf_counter()
        proc = subprocess.run(command, capture_output=True, check=True, encoding="utf-8",
                              env=dict(os.environ, PYTHONIOENCODING="utf-8"))
        seconds = time.perf_counter() - started
        summary = json.loads(proc.stdout)
        verified = validate(dest / "Сверка.xlsx", summary, size)
        elapsed.append(seconds)
        print(f"{size} строк, прогон {index}: {seconds:.3f} с, проверки пройдены.", flush=True)
    return dict(rows=size, seconds=[round(v, 3) for v in elapsed],
                median_seconds=round(statistics.median(elapsed), 3),
                max_seconds=round(max(elapsed), 3), verified=verified)


def engine_digest():
    """Метки исходников и настроек связывают серии с одной редакцией движка."""
    skill = ROOT / "skill"
    sources = sorted([*(skill / "scripts").glob("*.py"), *(skill / "references").glob("*.json")])
    digest = hashlib.sha256()
    for path in sources:
        digest.update(path.relative_to(skill).as_posix().encode() + b"\0" +
                      path.read_bytes().replace(b"\r\n", b"\n") + b"\0")
    return digest.hexdigest()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, default=ROOT / "build/benchmark.json")
    args = parser.parse_args()
    result = {"measured_at_utc": datetime.now(timezone.utc).isoformat(timespec="seconds"),
              "engine_sha256": engine_digest(),
              "environment": {"os": platform.system(), "os_version": platform.version(),
                              "architecture": platform.machine(), "logical_cpu": os.cpu_count(),
                              "python": platform.python_version(), "openpyxl": openpyxl.__version__},
              "method": "Три отдельных процесса CLI на размер. Включены запуск Python, чтение трёх XLSX, расчёт, запись XLSX и вывод JSON. Подготовка данных и повторное чтение результата исключены из времени. Кеш ОС не очищался. Модель и GigaCowork в замер не входят."}
    with tempfile.TemporaryDirectory() as temp:
        result["measurements"] = [measure(Path(temp) / str(n), n) for n in SIZES]
    if result["engine_sha256"] != engine_digest():
        raise RuntimeError("Во время испытания изменились код или настройки движка. Повторите замер.")
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(result, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
