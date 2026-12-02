"""Сравнение двух самостоятельных серий GigaCowork по заранее заданным тринадцати задачам."""
import argparse
import hashlib
import json
from pathlib import Path
import re
import statistics
import sys

from check_downloads import CURRENT_PACKAGE, DATASETS, RC1_SHA256
from exact_reply import expected_bodies
from verify import ROOT, content


def read(path):
    return json.loads(path.read_bytes())


def extra_file_link(reply, bodies):
    """Исторический текст сохраняется целиком; отдельной метрикой считаем только добавленный хвост со ссылкой."""
    for template in set(bodies.values()):
        if reply.startswith(template):
            tail = reply[len(template):]
            if re.fullmatch(r"\s*(?:📎\s*)?(?:\[[^\]\n]+\]\([^\n)]+\)|Сверка[^\n]*\.xlsx)\s*", tail):
                return True
    return False


def series(directory, package, *, allow_partial=False):
    data = read(directory/"downloads.json")
    browser = read(directory/"replies.json")
    digest = hashlib.sha256(package.read_bytes()).hexdigest()
    if data["agent_zip_sha256"] != digest or browser["agent_zip_sha256"] != digest:
        raise ValueError("Архив не совпадает с серией.")
    if browser["text"] != "" or data["planned_tasks"] != 13 or (not allow_partial and not data["complete_series"]):
        raise ValueError("Для сравнения нужны 13 самостоятельных задач с пустым вводом.")
    expected = {(g, i) for g in DATASETS for i in (1, 2, 3)} | {("base", 4)}
    original = {(r["dataset"],r["run"]):r for r in browser["runs"]}
    checked = {(r["dataset"],r["run"]):r for r in data["reply_checks"]}
    physical = {(r["dataset"],r["run"]):r for r in data["runs"]}
    observed=set(original)
    missing={(r["dataset"],r["run"]) for r in data["missing_tasks"]}
    if (not observed <= expected or set(checked)!=observed or missing!=expected-observed
            or data["complete_series"] != (observed==expected) or len(browser["runs"])!=len(observed)
            or len(data["reply_checks"])!=len(observed)):
        raise ValueError("Состав наблюдений расходится с первоначальным планом.")
    bodies = {g:expected_bodies(content(ROOT/"fixtures"/folder/"Эталон.xlsx"), "card") for g,folder in DATASETS.items()}
    tasks = {}
    for key in sorted(observed):
        record, audit = original[key], checked[key]
        text = record["reply"]
        if hashlib.sha256(text.encode()).hexdigest() != audit["sha256"] or audit["sha256"] != record["reply_sha256"]:
            raise ValueError("Исходное сообщение не подтверждено отпечатком.")
        name = f"{key[0]}/{key[1]}"
        tasks[name] = {"seconds":record["seconds"], "exact":audit["exact_body"]["passed"],
                       "extra_file_link_only":extra_file_link(text, bodies[key[0]]),
                       "workbook_passed":physical[key]["passed"] if key in physical else None,
                       "first_click":audit["first_click_downloaded"],"card":record["attachment_card"]}
    aggregate = data["aggregate"]
    seconds = [r["seconds"] for r in tasks.values()]
    summary = {"agent_zip_sha256":digest,"tasks":len(tasks),"planned":len(expected),"complete_series":data["complete_series"],
               "missing_tasks":data["missing_tasks"],"median_seconds":statistics.median(seconds) if seconds else None,
               "maximum_seconds":max(seconds) if seconds else None,"within_60_seconds":sum(s <= 60 for s in seconds),
               **({"not_started_reason":data["not_started_reason"]} if not seconds else {}),
               "exact_bodies":sum(r["exact"] for r in tasks.values()),
               "extra_file_link_only":sum(r["extra_file_link_only"] for r in tasks.values()),
               "workbooks":aggregate["workbooks"],"workbooks_passed":aggregate["workbooks_passed"],
               "workbooks_failed":aggregate["workbooks_failed"],"first_click_downloads":aggregate["first_click_downloads"],
               "direct_without_confirmation":aggregate["direct_without_confirmation"],
               "full_first_attempt_passed":aggregate["full_first_attempt_passed"]}
    if summary["within_60_seconds"] != aggregate["ui_within_60_seconds"] or summary["exact_bodies"] != aggregate["exact_bodies_passed"]:
        raise ValueError("Суммарные результаты не воспроизводятся по сообщениям.")
    return summary, tasks


def compare():
    history = ROOT/"evidence/gigacowork-rc1-complete"
    before, old = series(history,history/"01-agent.zip")
    after, new = series(ROOT/"evidence/gigacowork",CURRENT_PACKAGE,allow_partial=True)
    if before["agent_zip_sha256"] != RC1_SHA256 or after["agent_zip_sha256"] == RC1_SHA256:
        raise ValueError("Для сравнения нужен RC1 и отличный от него архив новой серии.")
    if {r["card"] for r in new.values() if r["card"]} & {r["card"] for r in old.values() if r["card"]}:
        raise ValueError("Карточка прежней серии повторно включена в новую.")
    initial=read(ROOT/"evidence/native-rc1-published.json")
    full=read(history/"replies.json")
    by_id={(r["dataset"],r["run"]):r for r in full["runs"]}
    files={(r["dataset"],r["run"]):r for r in read(history/"downloads.json")["runs"]}
    if (initial["source_replies_sha256"]!="a06e65e4418304aa1700813c4f1dc2890374d2418d040a9380140f2c5fc68ccf"
            or initial["source_downloads_sha256"]!="931479046eb7fb97ea83e0ca15dde0b3ed1086e431ec6208e903e84d96a8d382"
            or len(initial["observations"])!=8 or len(initial["downloaded_books_at_publication"])!=3):
        raise ValueError("Исходный срез 8/13 при публикации RC1 не подтверждён.")
    for records,source in ((initial["observations"],by_id),(initial["downloaded_books_at_publication"],files)):
        for r in records:
            retained=source[r["dataset"],r["run"]]
            if any(retained[k]!=v for k,v in r.items()):
                raise ValueError("В полном срезе RC1 изменилось наблюдение, опубликованное ранее.")
    initial_summary={"source_commit":initial["source_commit"],"observed":8,"planned":13,**initial["metrics_at_publication"]}
    return {"rc1_published":initial_summary,"rc1_completed":before,"current":after,
            "pairs":[{"task":key,"rc1":old[key],"current":new.get(key),
            "delta_seconds":new[key]["seconds"]-old[key]["seconds"] if key in new else None} for key in sorted(old)],
            "source":"Для каждого архива предусмотрены отдельные задачи. Показаны фактически наблюдавшиеся результаты каждого архива."}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("--out",type=Path)
    mode.add_argument("--check",type=Path)
    args = parser.parse_args()
    try:
        measured = compare()
        if args.out:
            args.out.write_bytes((json.dumps(measured,ensure_ascii=False,indent=2)+"\n").encode())
        if args.check and measured != read(args.check):
            raise ValueError("Сравнительный протокол расходится с наблюдениями.")
        print(json.dumps({k:v for k,v in measured.items() if k != "pairs"},ensure_ascii=False))
    except (ValueError,OSError,KeyError) as exc:
        sys.exit(str(exc))
