"""Готовит сводку для оператора по уже проверенным материалам пилота."""
from statistics import median

from verify import passes_workbook


NAMES = {"base": "Базовый", "stores": "Магазины", "monthly": "Месяц", "winter": "Зима", "blind": "Закрытый набор"}


def counts(runs):
    workbooks = sum(1 for r in runs if r.get("workbook") and passes_workbook(r["workbook"]) and r.get("provenance_passed"))
    replies = sum(1 for r in runs if (r.get("exact_body") or {}).get("passed"))
    downloads = sum(1 for r in runs if r.get("receipt_passed") and r.get("downloaded_from_chat") is True
                    and r.get("unique_card") and r.get("first_click_downloaded") is True
                    and type(r.get("download_attempts")) is int and r["download_attempts"] == 1)
    timely = sum(1 for r in runs if r.get("seconds") is not None and 0 < r["seconds"] <= 60)
    clean = sum(1 for r in runs if r.get("errors") == [])
    return clean, workbooks, replies, downloads, timely


def duration(seconds):
    # Сохраняем полную точность решения о пороге, округляем только подпись времени.
    return f"{seconds:.7f}".rstrip("0").rstrip(".").replace(".", ",")


def render_summary(report):
    verdict = "пройдена" if report["technical_pass"] else "требует разбора"
    rows = ["# Итоги пилота", "", f"**Техническая проверка {verdict}.**", "",
            "| Набор | Задачи без замечаний | Книга и паспорт | Ответ по шаблону | Скачано с первого нажатия | До 60 с |",
            "|---|---:|---:|---:|---:|---:|"]
    issues = []
    for reason in report.get("plan_errors", []):
        issues.append(("План серии", reason))
    all_runs = []
    for group, result in report["groups"].items():
        runs = result["runs"]
        name = NAMES.get(group, group)
        all_runs.extend(runs)
        cells = " | ".join(f"{n}/{len(runs)}" for n in counts(runs))
        rows.append(f"| {name} | {cells} |")
        for reason in result["dataset_errors"]:
            issues.append((name, reason))
        if not result["consistent"]:
            issues.append((name, "Для подтверждения воспроизводимости нужны все книги набора с одинаковым содержимым таблиц."))
        for index, run in enumerate(runs, 1):
            where = f"{group}/run-{index}"
            issues.extend((where, reason) for reason in run["errors"])
            workbook = run.get("workbook") or {}
            issues.extend((where, message) for message in workbook.get("schema_errors", []))
            examples = workbook.get("cell_differences", [])
            if examples:
                sample = examples[0]
                issues.append((where, f"Первое несовпадение значений: {sample['sheet']}!{sample['cell']}, поле «{sample['field']}»."))

    total = len(all_runs)
    cells = " | ".join(f"{n}/{total}" for n in counts(all_runs))
    rows.append(f"| **Всего** | {cells} |")
    times = [r["seconds"] for r in all_runs if r.get("seconds") is not None and r["seconds"] > 0]
    if times:
        rows.extend(["", f"Время измерено для {len(times)} из {total} задач. Медиана — {duration(median(times))} с, "
                     f"максимум — {duration(max(times))} с."])
    else:
        rows.extend(["", "Подтверждённых измерений времени пока нет."])
    if issues:
        rows.extend(["", "## Замечания", ""])
        grouped = {}
        for where, reason in issues:
            grouped.setdefault(reason, []).append(where)
        for reason, locations in grouped.items():
            # Ошибка может содержать произвольное имя файла. Выводим её как простой текст.
            rows.append("    " + ", ".join(dict.fromkeys(locations)))
            rows.extend("    " + line for line in reason.splitlines())
            rows.append("")
    rows.extend(["", "[Полные результаты по каждой задаче](результат-проверки.json)"])
    return "\n".join(rows) + "\n"
