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
from openpyxl.utils import get_column_letter
from chat_audit import expected_chat, reply_errors
from exact_reply import exact_body

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "skill/scripts"))
from inputs import percent_format

GOLD = ROOT/"fixtures/Эталон.xlsx"
DATASETS = {"base": "", "stores": "Магазины", "monthly": "Месяц", "winter": "Зима"}
MAX_CELL_EXAMPLES = 25


def diagnostic_value(value):
    """Сохраняет различие между датой Excel и внешне похожей строкой в JSON."""
    if value is None or isinstance(value, (str, bool, int, float)):
        return value
    return {"type": type(value).__name__, "value": str(value)}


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


def inspect_display(sheet, rows, headers):
    """Проверяет доступность таблицы и единицы, в которых Excel показывает её числа."""
    if sheet.sheet_state != "visible":
        yield f"{sheet.title}. Обязательный лист скрыт."
    for index, dim in sheet.row_dimensions.items():
        if dim.hidden and 1 <= index <= len(rows) and any(v is not None for v in rows[index - 1]):
            yield f"{sheet.title}. Скрыта строка {index} с данными."
    for dim in sheet.column_dimensions.values():
        if dim.hidden and dim.min <= len(headers):
            first, last = dim.min, min(dim.max, len(headers))
            yield f"{sheet.title}. Скрыты столбцы {get_column_letter(first)}–{get_column_letter(last)}."
    if sheet.title != "Отклонения":
        return
    percent = {"Отклонение, % (кВт·ч)", "Отклонение, % (руб.)"}
    absolute = {"Потребление, кВт·ч", "Начислено без НДС, руб.", "Норматив, кВт·ч",
                "Норматив, руб.", "Отклонение, кВт·ч", "Отклонение, руб."}
    for column, name in enumerate(headers, 1):
        if name not in percent and name not in absolute:
            continue
        for index, row in enumerate(rows[1:], 2):
            value = row[column - 1] if column <= len(row) else None
            if type(value) not in (float, int):
                continue
            cell = sheet.cell(index, column)
            if percent_format(cell.number_format or "General", value) != (name in percent):
                error = "доля отображается без процентного формата" if name in percent else "абсолютная величина отображается в процентах"
                yield f"{sheet.title}!{cell.coordinate}. Колонка «{name}»: {error}."


def workbook_details(path, actual, gold):
    book = load_workbook(path, data_only=False)
    try:
        formulas = {}
        examples = []
        problems = 0
        for sheet in book:
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.data_type == "f":
                        formulas[sheet.title, cell.row, cell.column] = cell.value
            rows = actual[sheet.title]
            reference = gold.get(sheet.title)
            if rows and reference and rows[0] == reference[0]:
                for message in inspect_display(sheet, rows, reference[0]):
                    problems += 1
                    if len(examples) < MAX_CELL_EXAMPLES:
                        examples.append(message)
        if problems > len(examples):
            examples.append(f"Дополнительных замечаний к отображению: {problems - len(examples)}.")
        return formulas, examples
    finally:
        book.close()


def passes_workbook(result):
    return (result["schema"] and result["accuracy"] >= .95 and result["invented"] == 0
            and all(v >= .95 for cols in result["fields"].values() for v in cols.values()))


def trace_errors(sheets):
    """Проверяет связь трёх представлений результата независимо от порога 95%."""
    details = sheets["Отклонения"][1:]
    ledger = sheets["Журнал решений"][1:]
    register = sheets["Реестр исключений"][1:]
    messages = []
    expected_cases = {}
    for i, (detail, log) in enumerate(zip(details, ledger), 2):
        source, doc, store, period, _, status, reason = log
        if (store, period, status, reason) != (detail[0], detail[1], detail[-2], detail[-1]):
            messages.append(f"Строка {i}. Журнал и отклонения описывают разные решения.")
        if not isinstance(reason, str) or not reason.strip():
            messages.append(f"Исходная строка {source}. В журнале отсутствует основание.")
        if status not in ("В норме", "Превышение"):
            expected_cases[source] = (store, period, doc, status)
    if Counter(r[0] for r in register) != Counter(expected_cases.keys()):
        messages.append("Состав реестра расходится со статусами строк журнала.")
    for source, store, period, doc, status, reason, action in register:
        if expected_cases.get(source) != (store, period, doc, status):
            messages.append(f"Исходная строка {source}. Реквизиты реестра расходятся с журналом.")
        if not all(isinstance(s, str) and s.strip() for s in (reason, action)):
            messages.append(f"Исходная строка {source}. В реестре отсутствует причина или действие.")
    return messages


def score(path, reference=GOLD):
    gold, actual = content(reference), content(path)
    formulas, display_errors = workbook_details(path, actual, gold)
    structure = []
    if list(gold) != list(actual):
        structure.append("Состав или порядок листов расходится с эталоном.")
    source_lines = [r[0] for r in gold["Журнал решений"][1:]]
    if len(set(source_lines)) != len(source_lines) or len(source_lines) != len(gold["Отклонения"]) - 1:
        raise ValueError("Эталон должен связывать каждое начисление с уникальной исходной строкой журнала.")
    fields, misses, sizes = {}, [], {}
    examples = []
    mismatch_count = 0
    bad_lines = set()
    invented = 0
    for sheet, (headers, *expected) in gold.items():
        rows = actual.get(sheet, [()])[1:]
        sizes[sheet] = len(rows)
        if not actual.get(sheet) or actual[sheet][0] != headers:
            structure.append(f"{sheet}. Отличаются заголовки или их порядок.")
        if len(rows) != len(expected):
            structure.append(f"{sheet}. Ожидалось строк {len(expected)}, получено {len(rows)}.")
        if sheet in ("Журнал решений", "Реестр исключений"):
            wanted = Counter(r[0] for r in expected)
            present = Counter(r[0] for r in rows)
            if wanted != present:
                structure.append(f"{sheet}. Расходятся исходные строки. Пропущено {list((wanted-present).elements())}, лишние или повторены {list((present-wanted).elements())}.")
        counts = [0]*len(headers)
        for i, record in enumerate(expected):
            row = rows[i] if i < len(rows) else ()
            flags = []
            for j, v in enumerate(record):
                has_cell = j < len(row)
                is_formula = (sheet, i + 2, j + 1) in formulas
                value = row[j] if has_cell else None
                if v is None and (value is not None or is_formula):
                    invented += 1
                matches = has_cell and equal(value, v) and not (is_formula and value is None)
                flags.append(matches)
                if not matches:
                    mismatch_count += 1
                    if len(examples) < MAX_CELL_EXAMPLES:
                        sample = {"sheet": sheet, "cell": f"{get_column_letter(j + 1)}{i + 2}", "field": headers[j],
                                  "source_line": source_lines[i] if sheet == "Отклонения" else record[0],
                                  "expected": diagnostic_value(v), "actual": diagnostic_value(value)}
                        if is_formula:
                            formula = formulas[sheet, i + 2, j + 1]
                            sample["formula"] = formula if isinstance(formula, str) else getattr(formula, "text", type(formula).__name__)
                        if not has_cell:
                            sample["missing_cell"] = True
                        examples.append(sample)
            counts = [n+int(ok) for n, ok in zip(counts, flags)]
            if not all(flags):
                bad_lines.add(source_lines[i] if sheet == "Отклонения" else record[0])
                misses.append([sheet, i+2, [h for h, ok in zip(headers, flags) if not ok]])
        size = max(len(expected), len(rows))
        fields[sheet] = {h: (n/size if size else 1.0) for h, n in zip(headers, counts)}
    if not structure:
        structure.extend(trace_errors(actual))
    structure.extend(display_errors)
    # Хеш v2 различает дату и текст ISO, а также формулы с одинаковым сохранённым значением.
    raw = json.dumps([list(actual.items()), list(formulas.items())], ensure_ascii=False,
                     default=lambda v: [type(v).__name__, v.isoformat()] if isinstance(v, date) else str(v))
    exact = len(set(source_lines) - bad_lines)
    total = max(len(source_lines), sizes["Отклонения"])
    return {"schema": not structure, "schema_errors": structure, "rows": sizes, "exact": exact, "total": total,
            "accuracy": exact/total if total else 1.0, "fields": fields, "invented": invented,
            "errors": misses, "source_lines_with_errors": sorted(bad_lines), "hash_version": 2,
            **({"cell_differences": examples, "mismatched_cells": mismatch_count} if mismatch_count else {}),
            "sha256": hashlib.sha256(raw.encode()).hexdigest()}


def verify(folder, harness, output, dataset=GOLD.parent):
    reference = dataset/"Эталон.xlsx"
    reference_sheets = content(reference)
    expected_counts = [value for _, value in expected_chat(reference_sheets)]
    inputs = sorted((dataset/"Вход").glob("*.xlsx"))
    results = []
    for i in range(1, 4):
        dest = folder/f"run-{i}"
        report = dest/"Сверка.xlsx"
        observation_errors = []
        if harness:
            log = json.loads((dest/"run.json").read_text(encoding="utf-8"))
            seconds = log["seconds"]
            if log.get("reply_source") == "facts_only":
                observation_errors.append("Выдана фактическая сводка. Ответ модели отсутствует.")
            summary = log["tool_output"]
            event = log.get("event")
            attached = event.get("attachments") if isinstance(event, dict) else None
            if (not isinstance(attached, list) or not all(isinstance(p, str) for p in attached)
                    or event.get("text") != "" or len(inputs) != 3
                    or sorted(Path(p.replace("\\", "/")).name for p in attached) != sorted(p.name for p in inputs)):
                observation_errors.append("Журнал не подтверждает запуск с пустым текстом и тремя исходными вложениями.")
            observation_errors.extend(reply_errors(log.get("reply"), reference_sheets,
                                                  strict_template=log.get("provider") == "GigaChat API"))
            if not isinstance(log.get("reply"), str) or not exact_body(
                    log["reply"], reference_sheets, "local", fallback=log.get("reply_source") == "facts_only")["passed"]:
                observation_errors.append("Текст сообщения отличается от всех разрешённых вариантов независимого эталона.")
        else:
            started = time.perf_counter()
            call = [sys.executable, str(ROOT/"skill/scripts/reconcile.py"), "--output-dir", str(dest),
                    *map(str, inputs)]
            proc = subprocess.run(call, check=True, capture_output=True, encoding="utf-8",
                                  env=dict(os.environ, PYTHONIOENCODING="utf-8"))
            seconds = round(time.perf_counter() - started, 3)
            summary = json.loads(proc.stdout)
        counts = [summary.get(k) for k in ("rows", "normal", "exceeded", "exceptions", "questions")]
        if not all(type(v) is int for v in counts) or counts != expected_counts:
            observation_errors.append("Итоги расчёта не совпали с независимой разметкой.")
        if type(seconds) not in (int, float) or not 0 < seconds <= 60:
            observation_errors.append("Время ответа должно быть положительным и не больше 60 секунд.")
        results.append(dict(run=i, seconds=seconds, observation_errors=observation_errors, **score(report, reference)))
    stable = len({r["sha256"] for r in results}) == 1
    passed = stable and all(passes_workbook(r) and not r["observation_errors"] for r in results)
    payload = {"mode": "агент" if harness else "скрипт", "consistent": stable, "passed": passed, "runs": results}
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({k: payload[k] for k in ("mode","consistent","passed")}, ensure_ascii=False))
    return passed


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--folder", type=Path, default=ROOT/"build/control")
    mode = p.add_mutually_exclusive_group()
    mode.add_argument("--harness", action="store_true", help="Оценить уже выполненные прогоны модели")
    mode.add_argument("--compare", type=Path, metavar="XLSX", help="Сверить одну готовую книгу с эталоном")
    p.add_argument("--out", type=Path, help="Записать метрики в JSON")
    p.add_argument("--dataset", type=Path, default=GOLD.parent, help="Каталог с Вход/ и Эталон.xlsx")
    args = p.parse_args()
    if args.compare:
        reference = args.dataset / "Эталон.xlsx"
        if args.out and args.out.resolve() in {reference.resolve(), args.compare.resolve()}:
            p.error("Для JSON нужен путь, отличный от результата и эталона.")
        result = score(args.compare, reference)
        passed = passes_workbook(result)
        payload = json.dumps({"passed": passed, **result}, ensure_ascii=False, indent=2)
        if args.out:
            args.out.parent.mkdir(parents=True, exist_ok=True)
            args.out.write_text(payload, encoding="utf-8")
        else:
            print(payload)
        sys.exit(0 if passed else 1)
    sys.exit(0 if verify(args.folder, args.harness, args.out or ROOT/"build/metrics.json", args.dataset) else 1)
