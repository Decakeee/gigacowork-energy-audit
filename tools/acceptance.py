"""Локальная сверка результатов из пространства заказчика с независимым эталоном."""
import argparse
from collections import Counter
from datetime import datetime
import json
from pathlib import Path
import re
import sys
from zipfile import BadZipFile

from verify import ROOT, content, score


def datasets(blind):
    if blind:
        return {"blind": blind}
    return {"base": ROOT/"fixtures", "stores": ROOT/"fixtures/Магазины", "monthly": ROOT/"fixtures/Месяц"}


def prepare(folder, sets):
    folder.mkdir(parents=True, exist_ok=False)
    for group in sets:
        for i in range(1,4):
            task = folder/group/f"run-{i}"
            task.mkdir(parents=True)
            form = {"task_id":"", "sent_at":"", "file_ready_at":"", "input_text":None,
                    "attachment_names":[], "agent_selected":None, "downloaded_from_chat":None}
            (task/"наблюдение.json").write_text(json.dumps(form, ensure_ascii=False, indent=2),encoding="utf-8")


def elapsed(form):
    start, end = [datetime.fromisoformat(form[k].replace("Z","+00:00")) for k in ("sent_at","file_ready_at")]
    if start.utcoffset() is None or end.utcoffset() is None:
        raise ValueError("Для обеих отметок времени нужен часовой пояс.")
    return (end-start).total_seconds()


def expected_chat(sheets):
    counts = Counter(r[-2] for r in sheets["Отклонения"][1:])
    statuses = [sum(counts.values()), counts["В норме"], counts["Превышение"],
                sum(v for k,v in counts.items() if k.startswith("Исключение")), counts["Требуется уточнение"]]
    return list(zip(("Проверено строк","В норме","Превышений","Исключений","Требуют уточнения"), statuses))


def inspect(task, dataset, used_ids):
    form = json.loads((task/"наблюдение.json").read_text(encoding="utf-8-sig"))
    identity = str(form["task_id"] or "").strip()
    errors = []
    if not identity or identity in used_ids:
        errors.append("Отсутствует уникальный идентификатор задачи.")
    used_ids.add(identity)
    files = sorted(p.name for p in (dataset/"Вход").glob("*.xlsx"))
    if (len(files) != 3 or sorted(form["attachment_names"]) != files or form["input_text"] != ""
            or form["agent_selected"] is not True or form["downloaded_from_chat"] is not True):
        errors.append("Не подтверждены выбор агента, три вложения, пустой текст и скачивание результата.")
    seconds = elapsed(form)
    if not 0 < seconds <= 60:
        errors.append("Время вне интервала (0; 60] секунд.")
    reference = dataset/"Эталон.xlsx"
    result = score(task/"Сверка.xlsx", reference)
    if (not result["schema"] or result["invented"] or result["accuracy"] < .95
            or any(v < .95 for fields in result["fields"].values() for v in fields.values())):
        errors.append("Файл расходится с требованиями к схеме, точности или пропускам.")
    reply = (task/"ответ.txt").read_text(encoding="utf-8-sig")
    sheets = content(reference)
    for name,value in expected_chat(sheets):
        matches = re.findall(r"(?<!\w)" + re.escape(name) + r"\s*:\s*(\d+)\b(?![.,]\d)", reply, re.I)
        if matches != [str(value)]:
            errors.append(f"Проверить счётчик «{name}» в чате.")
    if "черновик уведомления" not in reply.casefold() or "сверка.xlsx" not in reply.casefold():
        errors.append("Проверить наличие уведомления и файла в сохранённом ответе.")
    notification = reply.partition("Черновик уведомления.")[2]
    docs = [str(r[1]) for r in sheets["Журнал решений"][1:] if r[-2] == "Превышение"]
    if any(not re.search(r"(?<![\w-])" + re.escape(doc) + r"(?![\w-])", notification) for doc in docs[:5]):
        errors.append("В уведомлении пропущен документ с превышением.")
    months = {(r[0],r[1]):r[-1] for r in sheets["Отклонения"][1:] if "Месяц: сверено" in str(r[-1])}
    over = sum("порог превышен." in reason for reason in months.values())
    partial = sum("Вне итога:" in reason for reason in months.values())
    if over or partial:
        expected = f"Месячных превышений по сверенным документам: {over}; групп с неполным составом: {partial}."
        if expected not in notification:
            errors.append("Месячные предупреждения в чате расходятся с эталоном.")
    return {"seconds": seconds, "errors": errors, "workbook": result}


def review(folder, sets):
    groups, used = {}, set()
    for group, dataset in sets.items():
        runs = []
        for i in range(1,4):
            try:
                run = inspect(folder/group/f"run-{i}", dataset, used)
            except (OSError, ValueError, TypeError, KeyError, BadZipFile) as exc:
                run = {"errors":[f"Не удалось прочитать материалы: {exc}"]}
            runs.append(run)
        hashes = [r["workbook"]["sha256"] for r in runs if "workbook" in r]
        stable = len(hashes) == 3 and len(set(hashes)) == 1
        groups[group] = {"consistent":stable, "passed":stable and all(not r["errors"] for r in runs), "runs":runs}
    return {"technical_pass":all(g["passed"] for g in groups.values()), "groups":groups}


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    mode = p.add_mutually_exclusive_group(required=True)
    mode.add_argument("--init",type=Path,help="Создать новый каталог для наблюдений")
    mode.add_argument("--check",type=Path,help="Проверить книги, чат и наблюдения")
    p.add_argument("--blind",type=Path,help="Отдельный путь к закрытым Вход/ и Эталон.xlsx заказчика")
    args = p.parse_args()
    if args.init:
        prepare(args.init,datasets(args.blind))
    else:
        report = review(args.check,datasets(args.blind))
        out = args.check/"результат-проверки.json"
        out.write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding="utf-8")
        print(f"Техническая проверка: {report['technical_pass']}. Подробности: {out}")
        sys.exit(0 if report["technical_pass"] else 1)
