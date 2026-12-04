"""Связывает реальные модельные прогоны с байтами поставки и независимыми эталонами."""
import argparse
import json
from pathlib import Path
import subprocess
import sys
import tempfile

from verify import ROOT, verify
from gigachat_run import chat_reply, model_brief
from harness import unpack
from replay import compare_reports

DATASETS = {"base": "", "stores": "Магазины", "monthly": "Месяц", "winter": "Зима"}


def check(directory, package, output):
    with tempfile.TemporaryDirectory() as temp:
        skill = Path(temp) / "skill"
        digest = unpack(skill, package)
        check_runs(directory, output, skill, digest)


def check_runs(directory, output, skill, digest):
    for name, folder in DATASETS.items():
        dataset = ROOT / "fixtures" / folder
        inputs = sorted((dataset / "Вход").glob("*.xlsx"))
        filenames = [p.name for p in inputs]
        rebuilt = skill.parent / name
        subprocess.run([sys.executable, "-X", "utf8", str(skill/"scripts/reconcile.py"),
                        "--output-dir", str(rebuilt), *map(str, inputs)], check=True, stdout=subprocess.PIPE)
        for run in range(1, 4):
            path = directory / name / f"run-{run}" / "run.json"
            log = json.loads(path.read_text(encoding="utf-8"))
            if log.get("agent_zip_sha256") != digest:
                raise ValueError(f"{name}/{run}: архив в журнале отличается от поставки.")
            if log.get("provider") != "GigaChat API" or not log.get("model", "").startswith("GigaChat"):
                raise ValueError(f"{name}/{run}: отсутствует идентификация стенда и модели.")
            if log.get("reply_source") != "model" or log.get("model_input") != model_brief(log["tool_output"]):
                raise ValueError(f"{name}/{run}: отсутствует подтверждение ответа модели по агрегированным данным.")
            event = log.get("event", {})
            if event.get("text") != "" or sorted(event.get("attachments", [])) != filenames:
                raise ValueError(f"{name}/{run}: событие запуска расходится с набором.")
            if not log.get("attempts") or log["attempts"][-1].get("validation_error"):
                raise ValueError(f"{name}/{run}: нет принятого черновика модели.")
            if log["attempts"][-1]["raw_reply"] != log["raw_reply"] or chat_reply(
                    log["raw_reply"], log["tool_output"]) != log["reply"]:
                raise ValueError(f"{name}/{run}: видимый ответ не воспроизводится из черновика модели.")
            comparison = compare_reports(path.with_name("Сверка.xlsx"), rebuilt/"Сверка.xlsx")
            if not comparison["passed"]:
                raise ValueError(f"{name}/{run}: сохранённая книга расходится с повторным расчётом: {comparison}")
        if not verify(directory/name, True, output/(name+".json"), dataset):
            raise ValueError(f"{name}: контрольная серия не прошла пороги.")
    print(f"Наборов: {len(DATASETS)}, запусков: {len(DATASETS) * 3}. SHA-256 поставки {digest}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--evidence", type=Path, default=ROOT/"evidence/gigachat")
    parser.add_argument("--package", type=Path, default=ROOT/"evidence/v1.6.0/01-agent.zip")
    parser.add_argument("--out", type=Path, default=ROOT/"build/evidence-check")
    args = parser.parse_args()
    check(args.evidence, args.package, args.out)
