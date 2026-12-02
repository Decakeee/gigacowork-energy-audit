"""Измеряет точность и полноту индивидуальных флагов в трёх запусках установленного ZIP."""
import argparse
from collections import Counter
from hashlib import sha256
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile

from openpyxl import load_workbook

from harness import unpack
from verify import ROOT, content, passes_workbook, score

sys.path.insert(0, str(ROOT / "skill/scripts"))
from inputs import read_input

DATASETS = {"base": "", "stores": "Магазины", "monthly": "Месяц", "winter": "Зима"}
NEGATIVE_DOCS = ("Э-001", "Э-002", "Э-005", "Э-006")
OVER = "Превышение"


def input_types(files):
    for path in files:
        role, records = read_input(path)
        if role == "charges":
            return {r["line"]: str(r.get("type") or "").strip().casefold().replace("ё", "е") for r in records}
    raise ValueError("В контрольной пачке отсутствует книга начислений.")


def document_flags(sheets, kinds):
    """Сводит повторные строки одного документа в одну метку. Неполные ключи различает по строке."""
    flags = {}
    seen = set()
    for line, document, store, period, _, status, _ in sheets["Журнал решений"][1:]:
        if line in seen or line not in kinds:
            raise ValueError(f"Исходная строка {line} повторена или отсутствует во входной книге.")
        seen.add(line)
        identifier = (str(store or ""), period.isoformat()[:10] if period else "",
                      str(document or ""), kinds[line])
        if not all(identifier):
            identifier += (f"строка {line}",)
        flags[identifier] = flags.get(identifier, False) or status == OVER
    if seen != set(kinds):
        raise ValueError("Из журнала исчезли исходные строки начислений.")
    return flags


def measures(counts):
    tp, fp, fn, tn = (counts[k] for k in ("tp", "fp", "fn", "tn"))
    return {"documents": tp + tn + fn + fp, "tp": tp, "fp": fp, "fn": fn, "tn": tn,
            "precision": tp / (tp + fp) if tp + fp else None,
            "recall": tp / (tp + fn) if tp + fn else None}


def compare(expected, actual):
    if expected.keys() != actual.keys():
        missing, extra = sorted(expected.keys() - actual.keys()), sorted(actual.keys() - expected.keys())
        raise ValueError(f"Состав документов расходится с эталоном. Пропущено: {missing}. Лишние: {extra}.")
    counts = Counter()
    errors = []
    for key, wanted in expected.items():
        found = actual[key]
        category = ("tp" if found else "fn") if wanted else ("fp" if found else "tn")
        counts[category] += 1
        if found != wanted:
            errors.append({"error": category, "document_key": list(key)})
    return dict(measures(counts), errors=errors)


def negative_dataset(root):
    """Четыре размеченных документа: ровно норматив, ровно порог, нулевой и меньший факт."""
    base = ROOT / "fixtures"
    inputs = root / "Вход"
    inputs.mkdir(parents=True)
    for name in ("Магазины.xlsx", "Нормативы.xlsx"):
        shutil.copyfile(base / "Вход" / name, inputs / name)
    charges = load_workbook(base / "Вход/Начисления.xlsx")
    try:
        sheet = charges.active
        doc_index = [c.value for c in sheet[1]].index("Номер документа") + 1
        retained = set()
        remove = []
        for i in range(2, sheet.max_row+1):
            doc = sheet.cell(i, doc_index).value
            if doc in NEGATIVE_DOCS and doc not in retained:
                retained.add(doc)
            else:
                remove.append(i)
        if retained != set(NEGATIVE_DOCS):
            raise ValueError("Исходные документы отрицательного контроля изменились.")
        for i in reversed(remove):
            sheet.delete_rows(i)
        charges.save(inputs / "Начисления.xlsx")
    finally:
        charges.close()
    # Эталон отбирается отдельно по журналу ручной разметки; номера после удаления строк новые.
    gold = load_workbook(base / "Эталон.xlsx")
    try:
        ledger, details, registry = gold["Журнал решений"], gold["Отклонения"], gold["Реестр исключений"]
        rows = [i for i in range(2, ledger.max_row+1)
                if ledger.cell(i, 2).value in NEGATIVE_DOCS and ledger.cell(i, 6).value == "В норме"]
        if len(rows) != len(NEGATIVE_DOCS):
            raise ValueError("Все четыре документа отрицательного контроля должны быть в норме по эталону.")
        for i in reversed(range(2, ledger.max_row+1)):
            if i not in rows:
                ledger.delete_rows(i)
                details.delete_rows(i)
        for i in range(2, ledger.max_row+1):
            ledger.cell(i, 1, i)
        registry.delete_rows(2, registry.max_row-1)
        gold.save(root / "Эталон.xlsx")
    finally:
        gold.close()


def run_script(script, arguments, working_dir):
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    env.pop("PYTHONPATH", None)
    process = subprocess.run([sys.executable, str(script), *map(str, arguments)], check=True,
                             encoding="utf-8", capture_output=True, env=env, cwd=working_dir, timeout=90)
    return process.stdout


def check_no_escalation(summary, sheets):
    if (summary["rows"] != 4 or summary["normal"] != 4 or
            any(summary[k] for k in ("exceeded", "exceptions", "questions", "monthly_alerts", "documents")) or
            summary["notification"] != "Превышений по проверенным строкам нет." or
            len(sheets["Реестр исключений"]) != 1):
        raise ValueError("Отрицательный контроль дал ложную эскалацию в книге или уведомлении.")


def series(name, folder, script, work):
    files = sorted((folder / "Вход").glob("*.xlsx"))
    gold_path = folder / "Эталон.xlsx"
    kinds = input_types(files)
    gold_flags = document_flags(content(gold_path), kinds)
    runs = []
    for number in range(1, 4):
        dest = work / name / f"run-{number}"
        dest.parent.mkdir(parents=True, exist_ok=True)
        summary = json.loads(run_script(script, ["--save-summary", "--output-dir", dest, *files], dest.parent))
        book = dest / "Сверка.xlsx"
        actual = content(book)
        measured = compare(gold_flags, document_flags(actual, kinds))
        workbook = score(book, gold_path)
        if name == "negative":
            check_no_escalation(summary, actual)
            # Рекомендации выбраны тестом. Без оснований в книге они не должны появиться в чате.
            draft = dest / "Выбор.json"
            draft.write_text('{"deviations":"compare_plan","exceptions":"verify_source"}', encoding="utf-8")
            reply = run_script(script.with_name("response.py"), [dest / "Сверка.json", draft], dest).strip()
            wanted = ("Проверено строк: 4. В норме: 4. Превышений: 0. Исключений: 0. Требуют уточнения: 0.\n\n"
                      "Черновик уведомления. Превышений по проверенным строкам нет.\n\n[Сверка.xlsx](Сверка.xlsx)")
            if reply != wanted:
                raise ValueError(f"В ответе отрицательного контроля изменились факты или появились лишние действия: {reply}")
        runs.append({"run": number, "confusion": measured, "rows_exact": workbook["exact"],
                     "rows_total": workbook["total"], "accuracy": workbook["accuracy"],
                     "minimum_field_accuracy": min(v for cols in workbook["fields"].values() for v in cols.values()),
                     "invented": workbook["invented"], "schema": workbook["schema"],
                     "workbook_content_sha256": workbook["sha256"],
                     "passed": passes_workbook(workbook) and measured["fp"] == measured["fn"] == 0})
    stable = len({r["workbook_content_sha256"] for r in runs}) == 1
    details = {"runs": runs, "field_accuracy_last_run": workbook["fields"], "consistent": stable,
               "passed": stable and all(r["passed"] for r in runs)}
    if name == "negative":
        details["expected_normal_document_numbers"] = list(NEGATIVE_DOCS)
        details["rendered_reply"] = reply
    else:
        details["reference_sha256"] = sha256(gold_path.read_bytes()).hexdigest()
    return details


def assess(package, folder):
    folder = folder.resolve()
    skill = folder / "skill"
    sha = unpack(skill, package)
    datasets = {name: ROOT / "fixtures" / suffix for name, suffix in DATASETS.items()}
    negative = folder / "negative-fixture"
    negative_dataset(negative)
    script = skill / "scripts/reconcile.py"
    results = {name: series(name, path, script, folder) for name, path in datasets.items()}
    control = series("negative", negative, script, folder)
    total = Counter()
    for result in results.values():
        for key in ("tp", "fp", "fn", "tn"):
            total[key] += result["runs"][0]["confusion"][key]
    return {"mode": "три локальных запуска каждого набора из ZIP, без вызова модели",
            "agent_zip_sha256": sha,
            "unit": "магазин, период, номер и тип начисления внутри набора; неполный ключ различается по исходной строке",
            "positive": "индивидуальное превышение хотя бы в одной строке документа",
            "aggregation": "по одному результату каждого из четырёх наборов; повторы и отдельный контроль исключены",
            "undefined_ratio": "null при нулевом знаменателе",
            "datasets": results, "micro": measures(total), "negative_control": control,
            "passed": all(item["passed"] for item in [*results.values(), control])}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--agent", type=Path, default=ROOT/"submission/01-agent.zip")
    parser.add_argument("--keep-dir", type=Path, help="Сохранить пятнадцать книг в новом каталоге")
    output = parser.add_mutually_exclusive_group()
    output.add_argument("--out", type=Path, help="Сохранить измерения и отпечатки отчётов")
    output.add_argument("--check", type=Path, help="Сравнить измерения с сохранённым протоколом")
    args = parser.parse_args()
    if args.keep_dir:
        args.keep_dir.mkdir(parents=True, exist_ok=False)
        result = assess(args.agent, args.keep_dir)
    else:
        with tempfile.TemporaryDirectory() as temp:
            result = assess(args.agent, Path(temp))
    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_bytes((json.dumps(result, ensure_ascii=False, indent=2)+"\n").encode())
    if args.check and json.loads(args.check.read_bytes()) != result:
        sys.exit("Измерения расходятся с опубликованным протоколом.")
    print(json.dumps({"passed": result["passed"], "micro": result["micro"]}, ensure_ascii=False))
    sys.exit(0 if result["passed"] else 1)
