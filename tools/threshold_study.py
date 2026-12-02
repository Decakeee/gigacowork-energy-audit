"""Факторный эксперимент по двум порогам на одних и тех же документах и нормативах."""
import argparse
from collections import Counter, defaultdict
from decimal import Decimal
from fractions import Fraction
import hashlib
import itertools
import json
import math
from pathlib import Path
import sys
import tempfile

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "skill/scripts"))
from reconcile import run

DATASETS = {
    "base": ROOT / "fixtures",
    "stores": ROOT / "fixtures/Магазины",
    "monthly": ROOT / "fixtures/Месяц",
}
COMPARABLE = {"В норме", "Превышение"}


def read_sheets(path):
    book = load_workbook(path, data_only=True, read_only=True)
    try:
        return {s.title: list(s.values) for s in book}
    finally:
        book.close()


def fraction(cell):
    return Fraction(str(cell))


def percentage(fact, norm):
    return 100 * (fraction(fact) / fraction(norm) - 1)


def same(a, b):
    if type(a) in (float, int) and type(b) in (float, int):
        return math.isclose(a, b, rel_tol=0, abs_tol=1e-10)
    return a == b


def expected_months(gold, limits):
    """Месячный сигнал из фактов эталона и одного норматива для каждой точки."""
    groups = defaultdict(list)
    for row in gold["Отклонения"][1:]:
        if row[0] and row[1] and row[-2] != "Исключение: дубль":
            groups[(row[0], row[1].strftime("%Y-%m"))].append(row)
    expected = {}
    for key, rows in groups.items():
        included = [row for row in rows if row[-2] in COMPARABLE]
        if len(rows) < 2 or not included:
            continue
        energy, money = (sum(fraction(row[column]) for row in included) for column in (2, 3))
        plan_e, plan_m = map(fraction, included[0][4:6])
        above = (100 * (energy / plan_e - 1) > limits[0] or
                 100 * (money / plan_m - 1) > limits[1])
        omitted = len(rows) - len(included)
        if above or omitted:
            expected[key] = (above, omitted)
    return expected


def inspect_case(gold, observed, summary, limits):
    """Сверяет каждое решение. Общие количества сами по себе не доказывают совпадение."""
    errors = []

    def check(ok, text):
        if not ok:
            errors.append(text)

    check(list(gold) == list(observed), "Изменился состав листов.")
    if errors:
        raise ValueError(errors[0])
    for name in gold:
        check(len(gold[name]) == len(observed[name]) and gold[name][0] == observed[name][0],
              f"Изменились размеры или заголовки таблицы «{name}».")
    if errors:
        raise ValueError(" ".join(errors))
    check(gold["Реестр исключений"] == observed["Реестр исключений"],
          "Состав, порядок или причины реестра исключений изменились.")
    flagged, drivers, borders = set(), Counter(), Counter()
    retained = 0
    expected_statuses = Counter()
    for idx, (reference, actual) in enumerate(zip(gold["Отклонения"][1:], observed["Отклонения"][1:]), 1):
        reference_log, actual_log = gold["Журнал решений"][idx], observed["Журнал решений"][idx]
        key = f"{reference_log[0]} · {reference_log[1]}"
        check(reference_log[:5] == actual_log[:5], f"{key}: изменились реквизиты или правило журнала.")
        expected = reference[-2]
        if expected in COMPARABLE:
            # Статус выводим из факта и плана эталона без обращения к расчёту навыка.
            ep, mp = percentage(reference[2], reference[4]), percentage(reference[3], reference[5])
            energy, money = ep > limits[0], mp > limits[1]
            expected = "Превышение" if energy or money else "В норме"
            if limits == (10, 10):
                check(expected == reference[-2], f"{key}: исходная метка расходится с фактом и планом.")
            for name, value, threshold, other in (("energy", ep, limits[0], money), ("money", mp, limits[1], energy)):
                if value == threshold and not other:
                    borders[name] += 1
            if energy or money:
                flagged.add(key)
                drivers["both" if energy and money else "energy" if energy else "money"] += 1
        else:
            retained += 1
            check(actual[-1] == reference[-1], f"{key}: изменилось основание ручной проверки.")
        check(all(same(a, b) for a, b in zip(reference[:11], actual[:11])),
              f"{key}: изменились факт, норматив, версия или отклонение.")
        check(actual[-2] == expected == actual_log[-2], f"{key}: ожидался статус «{expected}».")
        check(actual[-1] == actual_log[-1], f"{key}: расходятся основания на листах.")
        expected_statuses[expected] += 1
    counts = {
        "exceeded": expected_statuses["Превышение"],
        "normal": expected_statuses["В норме"],
        "questions": expected_statuses["Требуется уточнение"],
        "exceptions": sum(count for status, count in expected_statuses.items() if status.startswith("Исключение")),
        "rows": sum(expected_statuses.values()),
    }
    check(all(value == summary[key] for key, value in counts.items()), "Счётчики ответа расходятся с решениями.")
    months = expected_months(gold, limits)
    actual_months = {(m["store"], m["period"]): (m["over"], m["omitted"]) for m in summary["monthly_alerts"]}
    check(months == actual_months and len(months) == len(summary["monthly_alerts"]),
          "Месячные превышения или число исключённых документов расходятся с эталоном.")
    if errors:
        raise ValueError(" ".join(errors[:12]))
    return {"flagged": sorted(flagged), "manual_rows": retained,
            "drivers": {k: drivers[k] for k in ("energy", "money", "both")},
            "strict_boundaries": {k: borders[k] for k in ("energy", "money")},
            "monthly_exceeded": sum(v[0] for v in months.values()),
            "incomplete_months": sum(bool(v[1]) for v in months.values())}


def study(energy, money):
    profiles = list(itertools.product(sorted(set(energy)), sorted(set(money))))
    if (Decimal("10"), Decimal("10")) not in profiles:
        raise ValueError("Обе оси должны содержать опорный порог 10%.")
    result = {"baseline_pct": [10, 10], "input_sha256": {}, "profiles": []}
    references, inputs, by_dataset = {}, {}, {}
    for name, path in DATASETS.items():
        inputs[name] = sorted((path / "Вход").glob("*.xlsx"))
        gold = path / "Эталон.xlsx"
        references[name] = read_sheets(gold)
        result["input_sha256"][name] = {
            p.relative_to(path).as_posix(): hashlib.sha256(p.read_bytes()).hexdigest()
            for p in [*inputs[name], gold]}
        by_dataset[name] = {}
    with tempfile.TemporaryDirectory() as temp:
        folder = Path(temp)
        for i, limits in enumerate(profiles):
            settings = {"consumption_pct": str(limits[0]), "net_amount_pct": str(limits[1])}
            config = folder / "thresholds.json"
            config.write_text(json.dumps(settings), encoding="utf-8")
            for name in DATASETS:
                summary = run(inputs[name], folder / name / str(i), config)
                try:
                    checked = inspect_case(references[name], read_sheets(summary["file"]), summary, limits)
                except ValueError as exc:
                    raise ValueError(f"{name}, пороги {limits[0]} / {limits[1]}: {exc}") from exc
                by_dataset[name][limits] = checked
    for low, high in itertools.product(profiles, repeat=2):
        if low != high and all(a <= b for a, b in zip(low, high)):
            for name, rows in by_dataset.items():
                if not set(rows[high]["flagged"]).issubset(rows[low]["flagged"]):
                    raise ValueError(f"{name}: при ослаблении порогов появились новые документы с превышением.")
    for limits in profiles:
        groups = {}
        for name, rows in by_dataset.items():
            facts = rows[limits]
            marked, baseline = set(facts["flagged"]), set(rows[(10, 10)]["flagged"])
            groups[name] = {k: v for k, v in facts.items() if k != "flagged"}
            groups[name].update(exceeded=len(marked), added=sorted(marked - baseline),
                                removed=sorted(baseline - marked))
        result["profiles"].append({"energy_pct": str(limits[0]), "money_pct": str(limits[1]), "datasets": groups})
    result.update(passed=True, workbook_runs=len(DATASETS) * len(profiles),
                  row_checks=len(profiles) * sum(len(g["Отклонения"]) - 1 for g in references.values()))
    return result


def threshold(text):
    try:
        value = Decimal(text)
        if not value.is_finite() or value < 0:
            raise ValueError
    except (ArithmeticError, ValueError) as exc:
        raise argparse.ArgumentTypeError("Нужен конечный неотрицательный порог.") from exc
    return value


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--energy", nargs="+", type=threshold, default=[5, 10, 20], help="пороги по кВт·ч в процентах")
    parser.add_argument("--money", nargs="+", type=threshold, default=[5, 10, 20], help="пороги суммы без НДС в процентах")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--out", type=Path, help="записать результаты и перечень изменившихся документов")
    mode.add_argument("--check", type=Path, help="пересчитать и сравнить с сохранённым протоколом")
    args = parser.parse_args()
    result = study(args.energy, args.money)
    if args.check and json.loads(args.check.read_text(encoding="utf-8")) != result:
        raise ValueError("Результат отличается от сохранённого протокола.")
    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_bytes((json.dumps(result, ensure_ascii=False, indent=2) + "\n").encode())
    print(f"Успешно. Книг: {result['workbook_runs']}. Проверок строк: {result['row_checks']}.")


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError) as error:
        sys.exit(str(error))
