"""Перепроверяет отдельную серию из 13 выдач по квитанциям и независимым эталонам."""
import argparse
from datetime import datetime
from hashlib import sha256
import json
from pathlib import Path
import re
import sys

from check_downloads import check_collection
from check_evidence import DATASETS
from verify import ROOT


def verify_trial(folder, package, require_all=False, plan_path=None):
    collection = json.loads((folder / "collection.json").read_bytes())
    plan_path = plan_path or folder / "plan.json"
    has_plan = plan_path.is_file()
    if require_all and not has_plan:
        raise ValueError("Для приёмки требуется исходный план серии.")
    if has_plan:
        plan = json.loads(plan_path.read_bytes())
        slots = plan["slots"]
        keys = [(s["dataset"], s["run"]) for s in slots]
        if (plan["agent_zip_sha256"] != sha256(package.read_bytes()).hexdigest() or plan["text"] != ""
                or keys != [(r["dataset"], r["run"]) for r in collection]):
            raise ValueError("Архив или состав серии расходится с планом.")
        gold_hashes = {name: sha256((ROOT / "fixtures" / path / "Эталон.xlsx").read_bytes()).hexdigest()
                       for name, path in DATASETS.items()}
        for slot in slots:
            name = slot["dataset"]
            if name not in gold_hashes or slot.get("gold_sha256") != gold_hashes[name]:
                raise ValueError(f"{name}/{slot['run']}. Отпечаток эталона расходится с планом.")
        started = datetime.fromisoformat(plan["recorded_utc"].replace("Z", "+00:00"))
        by_slot = dict(zip(keys, slots))
        for row in collection:
            if not row.get("submitted_utc"):
                if require_all:
                    raise ValueError(f"{row['dataset']}/{row['run']}. Отсутствует время отправки задачи.")
                continue
            sent = datetime.fromisoformat(row["submitted_utc"].replace("Z", "+00:00"))
            if started.utcoffset() is None or sent.utcoffset() is None:
                raise ValueError("Для времени плана и отправки нужен часовой пояс.")
            if sent < started:
                raise ValueError("План зарегистрирован после отправки задачи.")
    report = check_collection(collection, folder, package=package)
    if has_plan:
        for run in report["runs"]:
            sources = by_slot[(run["dataset"], run["run"])]["inputs"].values()
            planned = sorted((s["in_task"], s["sha256"]) for s in sources)
            actual = sorted((s["name"], s["sha256"]) for s in run["input_passport"].values())
            if actual != planned:
                raise ValueError("Имена или контрольные суммы трёх вложений расходятся с планом.")
    tasks = set()
    for row in collection:
        identity = row["task_sha256"]
        if not re.fullmatch(r"[a-f0-9]{64}", identity) or identity in tasks:
            raise ValueError("Для каждого наблюдения нужна отдельная задача.")
        tasks.add(identity)
        clicked = datetime.fromisoformat(row["clicked_utc"].replace("Z", "+00:00"))
        if clicked.utcoffset() is None:
            raise ValueError("У времени нажатия должен быть указан часовой пояс.")
        if row.get("submitted_utc"):
            sent = datetime.fromisoformat(row["submitted_utc"].replace("Z", "+00:00"))
            if sent.utcoffset() is None or sent > clicked:
                raise ValueError("Нажатие зарегистрировано раньше отправки задачи.")
        if row["retrieval"] == "unavailable":
            continue
        book = (folder / row["dataset"] / f"run-{row['run']}" / "Сверка.xlsx").read_bytes()
        received = datetime.fromisoformat(row["downloaded_utc"].replace("Z", "+00:00"))
        if (row["download_attempts"] != 1 or row["first_click_downloaded"] is not True
                or received.utcoffset() is None
                or not 0 <= (received-clicked).total_seconds() <= 120
                or row["source_bytes"] != len(book) or row["source_sha256"] != sha256(book).hexdigest()):
            raise ValueError(f"{row['dataset']}/{row['run']}: квитанция не подтверждает файл после первого клика.")
    stats = report["aggregate"]
    required = ("workbooks_passed", "strict_replies_passed", "exact_bodies_passed", "first_response_cards",
                "first_click_downloads", "no_confirmations", "ui_within_60_seconds", "full_first_attempt_passed")
    passed = has_plan and report["complete_series"] and len(tasks) == 13 and all(stats[k] == 13 for k in required)
    if require_all and not passed:
        raise ValueError("Серия не выполнила все условия выдачи в 13 задачах.")
    return {"agent_zip_sha256": report["agent_zip_sha256"], "tasks": len(tasks), "passed": passed, **stats}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder", type=Path)
    parser.add_argument("--package", type=Path, required=True)
    parser.add_argument("--plan", type=Path, help="Исходный план, если он хранится отдельно от результатов")
    parser.add_argument("--require-all", action="store_true")
    args = parser.parse_args()
    try:
        result = verify_trial(args.folder, args.package, args.require_all, args.plan)
        stored = json.loads((args.folder / "result.json").read_bytes())
        if stored != result:
            raise ValueError("Сохранённые показатели расходятся с фактическими файлами.")
        print(json.dumps(result, ensure_ascii=False))
    except (OSError, ValueError, KeyError) as exc:
        sys.exit(str(exc))
