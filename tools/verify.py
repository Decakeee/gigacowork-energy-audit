"""Замер качества по сохранённому независимому эталону и журналам повторных запусков."""
import argparse
from collections import Counter
import hashlib
import json
import math
import os
import subprocess
import sys
import time
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
GOLD = ROOT/"fixtures/Эталон.xlsx"


def content(path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        return {s.title: list(s.values) for s in book}
    finally:
        book.close()


def equal(actual, expected):
    if isinstance(actual, bool) or isinstance(expected, bool):
        return type(actual) is type(expected) and actual == expected
    if type(actual) in (float, int) and type(expected) in (float, int):
        return math.isclose(actual, expected, rel_tol=0, abs_tol=1e-10)
    return actual == expected


def score(path, reference=GOLD):
    gold, actual = content(reference), content(path)
    schema = list(gold) == list(actual) and all(actual[k] and actual[k][0] == gold[k][0] for k in gold)
    fields, misses, sizes = {}, [], {}
    invented = 0
    exact = 0
    for sheet, (headers, *expected) in gold.items():
        rows = actual.get(sheet, [()])[1:]
        sizes[sheet] = len(rows)
        counts = [0]*len(headers)
        for i, record in enumerate(expected):
            row = rows[i] if i < len(rows) else ()
            flags = [j < len(row) and equal(row[j], v) for j, v in enumerate(record)]
            counts = [n+int(ok) for n, ok in zip(counts, flags)]
            if sheet == "Отклонения":
                exact += int(all(flags))
                invented += sum(v is None and j < len(row) and row[j] is not None for j, v in enumerate(record[:11]))
            if not all(flags):
                misses.append([sheet, i+2, [h for h, ok in zip(headers, flags) if not ok]])
        size = max(len(expected), len(rows))
        fields[sheet] = {h: (n/size if size else 1.0) for h, n in zip(headers, counts)}
        schema &= len(rows) == len(expected)
    # Отпечаток отражает порядок листов, значения, типы и порядок строк, независимо от метаданных ZIP.
    raw = json.dumps(list(actual.items()), ensure_ascii=False, default=lambda v: v.isoformat() if isinstance(v, date) else str(v))
    total = max(len(gold["Отклонения"])-1, sizes["Отклонения"], 1)
    return {"schema": bool(schema), "rows": sizes, "exact": exact, "total": total,
            "accuracy": exact/total, "fields": fields, "invented": invented, "errors": misses,
            "sha256": hashlib.sha256(raw.encode()).hexdigest()}


def verify(folder, harness, output, dataset=GOLD.parent):
    reference = dataset/"Эталон.xlsx"
    expected = Counter(r[-2] for r in content(reference)["Отклонения"][1:])
    expected_counts = [sum(expected.values()), expected["В норме"], expected["Превышение"],
                       sum(n for k,n in expected.items() if k.startswith("Исключение")), expected["Требуется уточнение"]]
    results = []
    for i in range(1, 4):
        dest = folder/f"run-{i}"
        report = dest/"Сверка.xlsx"
        if harness:
            log = json.loads((dest/"run.json").read_text(encoding="utf-8"))
            seconds = log["seconds"]
            summary = log["tool_output"]
        else:
            started = time.perf_counter()
            call = [sys.executable, str(ROOT/"skill/scripts/reconcile.py"), "--output-dir", str(dest),
                    *map(str, sorted((dataset/"Вход").glob("*.xlsx")))]
            proc = subprocess.run(call, check=True, capture_output=True, encoding="utf-8",
                                  env=dict(os.environ, PYTHONIOENCODING="utf-8"))
            seconds = round(time.perf_counter() - started, 3)
            summary = json.loads(proc.stdout)
        if [summary[k] for k in ("rows", "normal", "exceeded", "exceptions", "questions")] != expected_counts:
            raise ValueError("Итоги ответа не совпали с разметкой.")
        results.append(dict(run=i, seconds=seconds, **score(report, reference)))
    stable = len({r["sha256"] for r in results}) == 1
    passed = stable and all(r["schema"] and r["accuracy"] >= .95 and r["invented"] == 0
                            and all(v >= .95 for cols in r["fields"].values() for v in cols.values())
                            and r["seconds"] <= 60 for r in results)
    payload = {"mode": "агент" if harness else "скрипт", "consistent": stable, "passed": passed, "runs": results}
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({k: payload[k] for k in ("mode","consistent","passed")}, ensure_ascii=False))
    return passed


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--folder", type=Path, default=ROOT/"build/control")
    p.add_argument("--harness", action="store_true", help="Оценить уже выполненные прогоны модели")
    p.add_argument("--out", type=Path, default=ROOT/"build/metrics.json")
    p.add_argument("--dataset", type=Path, default=GOLD.parent, help="Каталог с Вход/ и Эталон.xlsx")
    args = p.parse_args()
    sys.exit(0 if verify(args.folder, args.harness, args.out, args.dataset) else 1)
