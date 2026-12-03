"""Подтверждает очерёдность действий и получение новых книг после одного нажатия."""
import argparse
from datetime import datetime, timedelta
from hashlib import sha256
import json
from pathlib import Path

from check_downloads import CURRENT_PACKAGE, ROOT, check_collection
from compare_native import assert_independent_series, series

DIRECTORY = ROOT / "evidence/gigacowork-serial"
PLAN_SHA = "7f49593e237fb232b70a8f8ed9d133014c99b86b9b08e3f13c81a46af7ffca89"


def instant(value):
    timestamp = datetime.fromisoformat(value.replace("Z", "+00:00"))
    if timestamp.utcoffset() is None:
        raise ValueError("Для отметки времени нужен часовой пояс.")
    return timestamp


def check(directory=DIRECTORY, *, require_all=False):
    raw = (directory / "plan.json").read_bytes()
    if sha256(raw).hexdigest() != PLAN_SHA:
        raise ValueError("План последовательной серии изменился.")
    plan = json.loads(raw)
    previous = ROOT / "evidence/gigacowork"
    for name, digest in plan["predecessor_sha256"].items():
        if sha256((previous / name).read_bytes()).hexdigest() != digest:
            raise ValueError(f"Изменилась предшествующая серия: {name}")
    audit = json.loads((directory / "downloads.json").read_bytes())
    if check_collection(audit["collection"], directory, partial=not audit["complete_series"]) != audit:
        raise ValueError("Проверка физических файлов расходится с протоколом.")
    summary, runs = series(directory, CURRENT_PACKAGE, allow_partial=True)
    comparisons = {"C": (summary, runs), "B": series(previous, CURRENT_PACKAGE)}
    for label, folder in (("A", "gigacowork-recovery"), ("RC1", "gigacowork-rc1-complete")):
        archive = ROOT / "evidence" / folder
        comparisons[label] = series(archive, archive / "01-agent.zip" if label == "RC1" else CURRENT_PACKAGE)
    assert_independent_series(comparisons)
    slots = [(s["dataset"], s["run"]) for s in plan["slots"]]
    clocks = json.loads((directory / "timings.json").read_bytes())
    if ([(r["dataset"], r["run"]) for r in clocks] != slots[:len(clocks)]
            or len(clocks) != summary["tasks"]):
        raise ValueError("Состав или порядок задач расходится с планом.")
    receipts = {(r["dataset"], r["run"]): r for r in audit["collection"]}
    ready = instant(plan["recorded_utc"])
    for row in clocks:
        slot = row["dataset"], row["run"]
        item = receipts[slot]
        if item.get("observation_lost") is True:
            if (item["retrieval"] != "unavailable" or item["download_attempts"] is not None
                    or item["first_click_downloaded"] is not None or row["clicked_utc"] is not None
                    or row["submitted_utc"] is not None):
                raise ValueError(f"{slot}: при потере наблюдения нельзя подтвердить скачивание или время нажатия.")
            observed = instant(row["observed_finished_utc"])
            if observed <= ready:
                raise ValueError(f"{slot}: наблюдение завершения нарушает хронологию.")
            ready = observed
            continue
        submitted, clicked = instant(row["submitted_utc"]), instant(row["clicked_utc"])
        if submitted <= ready or clicked < submitted or item["download_attempts"] != 1:
            raise ValueError(f"{slot}: нарушена очередность или обнаружено повторное нажатие.")
        if item["retrieval"] == "unavailable" and item["first_click_downloaded"] is False:
            ready = clicked + timedelta(seconds=120)
            continue
        if item["retrieval"] != "task_card" or item["first_click_downloaded"] is not True:
            raise ValueError(f"{slot}: противоречивое свидетельство о единственном нажатии.")
        ready = instant(item["downloaded_utc"])
        if not 0 <= (ready - clicked).total_seconds() <= 120:
            raise ValueError(f"{slot}: время получения вне заранее установленного интервала.")
    if require_all:
        # Время ответа фиксируется отдельно, как предусмотрено планом серии.
        criteria = ("workbooks_passed", "first_response_cards", "no_confirmations",
                    "exact_bodies_passed", "first_click_downloads")
        if not audit["complete_series"] or any(audit["aggregate"][key] != len(slots) for key in criteria):
            raise ValueError("Условие выпуска не выполнено: нужны 13 верных книг и ответов с первого раза без подтверждений.")
    return summary


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--require-all", action="store_true", help="Для выпуска требовать все 13 успешных первых нажатий.")
    try:
        result = check(require_all=parser.parse_args().require_all)
    except (OSError, ValueError, KeyError) as error:
        parser.exit(1, f"{error}\n")
    print(json.dumps(result, ensure_ascii=False))
