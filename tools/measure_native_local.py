"""Локальное парное сравнение двух архивов на четырёх одинаковых комплектах."""
import argparse
from hashlib import sha256
from io import BytesIO
import json
import os
from pathlib import Path
import platform
import shutil
from statistics import median
import subprocess
import sys
import tempfile
from time import perf_counter
from zipfile import ZipFile

import openpyxl


ROOT = Path(__file__).resolve().parents[1]
GROUPS = {"base": "", "stores": "Магазины", "monthly": "Месяц", "winter": "Зима"}


def extract(package, directory):
    with ZipFile(BytesIO(package)) as outer, ZipFile(BytesIO(outer.read("electricity-audit.zip"))) as skill:
        skill.extractall(directory)
    return directory / "scripts"


def run(scripts, name, *args):
    task = subprocess.run([sys.executable, str(scripts / name), *map(str, args)], check=True,
                          capture_output=True, env=dict(os.environ, PYTHONIOENCODING="utf-8"))
    return task.stdout


def excel_simulation(args):
    # Тот же реальный цикл чтения и записи XLSX в обоих вариантах. Сети и платформы нет.
    assert set(args) == {"op", "path", "template", "sheet", "anchor", "rows"} and args["op"] == "write"
    assert args["anchor"] == "A1" and args["rows"] == [["ID магазина"]]
    original = openpyxl.load_workbook(args["template"])
    try:
        original[args["sheet"]][args["anchor"]] = args["rows"][0][0]
        original.save(args["path"])
    finally:
        original.close()


def measure(kind, scripts, session, inputs):
    mark = perf_counter()
    if kind == "previous":
        calc = session / "result"
        run(scripts, "reconcile.py", "--save-summary", "--output-dir", calc, *inputs)
        name = run(scripts, "response.py", "--native-target", session).decode().strip()
        write = {"op": "write", "template": str(calc / "Сверка.xlsx"), "path": str(session / name),
                 "sheet": "Отклонения", "anchor": "A1", "rows": [["ID магазина"]]}
    else:
        header, _ = run(scripts, "response.py", "--prepare-native", session, *inputs,
                        "--select", "compare_plan", "verify_source").split(b"\n\n", 1)
        info = json.loads(header)
        write = info["excel_args"]
    prepared = perf_counter()
    excel_simulation(write)
    written = perf_counter()
    if kind == "previous":
        # print() старого CLI добавляет платформенный терминатор строки; это не часть UI-сообщения.
        body = run(scripts, "response.py", calc / "Сверка.json", "--select", "compare_plan", "verify_source",
                   "--delivery", "card").decode().splitlines()
        body = "\n".join(body)
    else:
        raw = run(scripts, "response.py", "--present-native", session / info["handoff"], "--body-sha256",
                  info["body_sha256"], "--card-name", Path(write["path"]).name, "--card-file", write["path"])
        assert sha256(raw).hexdigest() == info["body_sha256"]
        body = raw.decode()
    end = perf_counter()
    return Path(write["path"]), body, {"prepare": prepared-mark, "excel_simulation": written-prepared,
                                       "finalize": end-written, "workflow": end-mark}, end


def recorded_summary(path, prior, latest):
    """Проверяет сохранённые наблюдения и их медианы без повторного измерения времени."""
    from exact_reply import expected_bodies
    from verify import content
    data=json.loads(path.read_bytes())
    if data["archive_sha256"]!={"previous":sha256(prior).hexdigest(),"candidate":sha256(latest).hexdigest()}:
        raise ValueError("Сохранённые времена относятся к другим архивам.")
    runs=data["runs"]
    pairs=data["pairs_per_dataset"]
    observed={(r["dataset"],r["pair"],r["archive"]):r for r in runs}
    if len(runs)!=len(observed) or len(runs)!=len(GROUPS)*pairs*2 or pairs<2:
        raise ValueError("Состав пар неполный или содержит повторы.")
    for col,(group,folder) in enumerate(GROUPS.items()):
        ds=ROOT/"fixtures"/folder
        book=ds/"Эталон.xlsx"
        hashes={p.name:sha256(p.read_bytes()).hexdigest() for p in (ds/"Вход").glob("*.xlsx")}
        if data["fixtures"][group]!={"gold_sha256":sha256(book.read_bytes()).hexdigest(),"inputs":hashes}:
            raise ValueError("Не совпали отпечатки входов и эталона.")
        sheets=content(book)
        expected=expected_bodies(sheets,"card")["compare_plan/verify_source"]
        rows=len(sheets["Отклонения"])-1
        cells=sum(len(table)*len(table[0]) for table in sheets.values())
        for pair in range(1,pairs+1):
            names=("previous","candidate") if (pair+col)%2 else ("candidate","previous")
            for position,kind in enumerate(names,1):
                held=observed[group,pair,kind]
                if (held["position"]!=position or held["body_sha256"]!=sha256(expected.encode()).hexdigest() or
                        not held["exact_text"] or held["score_exact_rows"]!=rows or held["replay_checked_cells"]!=cells):
                    raise ValueError("Порядок, текст, число строк или ячеек расходятся с эталоном.")
    for kind,summary in data["summary"].items():
        group=[r for r in runs if r["archive"]==kind]
        for stage,stored in summary["median_seconds"].items():
            measured=median(r["seconds"][stage] for r in group)
            if abs(measured-stored)>0.0000011:
                raise ValueError("Медиана расходится с журналом.")
        for dataset,stored in summary["per_dataset_workflow_median_seconds"].items():
            part=[r["seconds"]["workflow"] for r in group if r["dataset"]==dataset]
            if abs(median(part)-stored)>0.0000011:
                raise ValueError("Медиана набора расходится с журналом.")
    return data["summary"]


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--prior-package", type=Path, default=ROOT / "evidence/gigacowork-rc1-complete/01-agent.zip")
    cli.add_argument("--package", type=Path)
    cli.add_argument("--pairs", type=int, default=4)
    cli.add_argument("--out", type=Path, default=ROOT / "build/native-local-timing.json")
    cli.add_argument("--check", type=Path, help="Сверить записанные пары, эталоны и медианы без запуска таймера")
    args = cli.parse_args()
    if args.pairs < 2:
        cli.error("Для чередования требуется не меньше двух пар каждого набора.")
    repo = ROOT
    sys.path.insert(0, str(repo / "tools"))
    from verify import score, content
    from replay import replay
    from exact_reply import exact_body
    prior = args.prior_package.read_bytes()
    latest = (args.package or repo / "submission/01-agent.zip").read_bytes()
    if args.check:
        print(json.dumps(recorded_summary(args.check,prior,latest),ensure_ascii=False))
        return
    if sha256(prior).hexdigest() != "73a54703e990959b57f8b11c9a2a5275229ebcf0f5ec774a12b425daecd67dca":
        cli.error("Требуется исходный установочный ZIP RC1.")
    samples = []
    with tempfile.TemporaryDirectory() as temp:
        base = Path(temp)
        scripts = {"previous": extract(prior, base / "previous"), "candidate": extract(latest, base / "candidate")}
        for pair in range(1, args.pairs + 1):
            for col, (group, folder) in enumerate(GROUPS.items()):
                ds = repo / "fixtures" / folder
                gold = ds / "Эталон.xlsx"
                marked = content(gold)
                order = ["previous", "candidate"] if (pair + col) % 2 else ["candidate", "previous"]
                for position, kind in enumerate(order, 1):
                    with tempfile.TemporaryDirectory(dir=base) as run_dir:
                        session = Path(run_dir)
                        inputs = [Path(shutil.copyfile(f, session / f.name)) for f in sorted((ds / "Вход").glob("*.xlsx"))]
                        actual, body, elapsed, concluded = measure(kind, scripts[kind], session, inputs)
                        repeat = replay(actual, inputs)
                        replayed = perf_counter()
                        marked_book = score(actual, gold)
                        exact = exact_body(body, marked, "card")["passed"]
                        assert repeat["passed"] and marked_book["exact"] == marked_book["total"] and exact
                        elapsed["independent_replay"] = replayed - concluded
                        elapsed["workflow_plus_independent_replay"] = elapsed["workflow"] + elapsed["independent_replay"]
                        samples.append({"dataset": group, "pair": pair, "position": position, "archive": kind,
                                        "seconds": {k: round(v, 6) for k, v in elapsed.items()},
                                        "replay_checked_cells": repeat["checked_cells"], "score_exact_rows": marked_book["exact"],
                                        "body_sha256": sha256(body.encode()).hexdigest(), "exact_text": exact})
    summary = {}
    for kind in ("previous", "candidate"):
        subset = [r for r in samples if r["archive"] == kind]
        summary[kind] = {"samples": len(subset), "agent_python_calls": 3 if kind == "previous" else 2,
                         "excel_simulations": 1,
                         "median_seconds": {stage: round(median(r["seconds"][stage] for r in subset), 6)
                                            for stage in subset[0]["seconds"]},
                         "per_dataset_workflow_median_seconds": {
                             group: round(median(r["seconds"]["workflow"] for r in subset if r["dataset"] == group), 6)
                             for group in GROUPS}}
    doc = {"method": "Парное локальное измерение. Реальная распаковка обоих архивов, отдельные процессы Python, "
                     "имитация Excel через openpyxl.load_workbook, запись A1 и save. Внешний независимый replay "
                     "и сравнение с ручным эталоном выполнены после каждого пути. Сеть и модель не использовались.",
           "timer": "perf_counter; подготовка входных путей до старта, внешняя проверка score после замера; "
                    "workflow_plus_independent_replay включает отдельный replay для обоих вариантов",
           "python": platform.python_version(), "system": platform.system(), "openpyxl": openpyxl.__version__,
           "prior_ref": "eb0ea14c91765ec3ac4b256a6f9b9e9fceb00c54", "archive_sha256": {"previous": sha256(prior).hexdigest(), "candidate": sha256(latest).hexdigest()},
           "pairs_per_dataset": args.pairs, "summary": summary, "runs": samples}
    doc["fixtures"] = {g:{"gold_sha256":sha256((repo/"fixtures"/folder/"Эталон.xlsx").read_bytes()).hexdigest(),
                         "inputs":{p.name:sha256(p.read_bytes()).hexdigest() for p in sorted((repo/"fixtures"/folder/"Вход").glob("*.xlsx"))}}
                       for g,folder in GROUPS.items()}
    args.out.parent.mkdir(parents=True,exist_ok=True)
    args.out.write_bytes((json.dumps(doc, ensure_ascii=False, indent=2) + "\n").encode())
    print(json.dumps(summary, ensure_ascii=False))


if __name__ == "__main__":
    main()
