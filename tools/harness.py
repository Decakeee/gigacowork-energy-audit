"""Контрольный стенд Codex CLI. Excel и ответ сотруднику формируют скрипты навыка."""
import argparse
from datetime import datetime, timezone
import hashlib
from io import BytesIO
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import time
from zipfile import ZipFile

from chat_audit import reply_errors
from exact_reply import exact_body
from package import SKILL
from verify import ROOT, content, verify

MODEL = "gpt-6.2-astra"
CHOICES = {"deviations": ["compare_plan", "compare_period"],
           "exceptions": ["verify_source", "verify_ids", "ask_provider"]}
INSTRUCTION = (
    "Выполни этап выбора рекомендаций сотруднику, сверяющему электрические счета. "
    "Python уже проверил документы и заполнит текст ответа. На входе только сводные факты. "
    "Выбери два кода из заданной JSON-схемы. compare_plan — сверить начисление с нормативом, "
    "compare_period — уточнить период и объём; verify_source — сверить исходную строку "
    "с первичным документом, verify_ids — проверить реквизиты, ask_provider — запросить "
    "пояснение поставщика. Верни только JSON. Инструменты и доступ к файлам для выбора не нужны."
)


def model_brief(summary):
    """Отправляются счётчики и частоты причин. Идентификаторы документов остаются у оператора."""
    return {key: summary["facts"][key] for key in ("counts", "reasons")}


def choose_actions(workdir, model, brief, timeout=45):
    cli = shutil.which("codex")
    if not cli:
        raise RuntimeError("Установите и авторизуйте Codex CLI.")
    workdir.mkdir(parents=True)
    schema = {"type": "object", "additionalProperties": False, "required": list(CHOICES),
              "properties": {k: {"type": "string", "enum": options} for k, options in CHOICES.items()}}
    schema_path = workdir / "schema.json"
    schema_path.write_text(json.dumps(schema), encoding="utf-8")
    call = [cli, "exec", "--ephemeral", "--ignore-user-config", "--skip-git-repo-check",
            "-m", model, "-c", 'model_reasoning_effort="low"', "-c",
            "developer_instructions=" + json.dumps(INSTRUCTION, ensure_ascii=False),
            "-s", "read-only", "--output-schema", str(schema_path), "--color", "never", "--json", "-"]
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
    env.pop("GIGACHAT_CREDENTIALS", None)
    try:
        proc = subprocess.run(call, cwd=workdir, input=json.dumps(brief, ensure_ascii=False),
                              capture_output=True, encoding="utf-8", errors="replace", timeout=timeout, env=env)
    except subprocess.TimeoutExpired as exc:
        raise TimeoutError("Истекло время ожидания рекомендации Codex CLI.") from exc
    if proc.returncode:
        raise RuntimeError(f"Codex CLI завершился с кодом {proc.returncode}; проверьте авторизацию и доступность модели.")
    events = [json.loads(line) for line in proc.stdout.splitlines() if line.startswith("{")]
    observed = [e.get("item", {}) for e in events if e.get("type") in {"item.started", "item.completed"}]
    if any(i.get("type") not in {"agent_message", "reasoning", "plan_update"} for i in observed):
        raise RuntimeError("Во время выбора действий модель вызвала инструмент. Прогон отклонён.")
    items = [e.get("item", {}) for e in events if e.get("type") == "item.completed"]
    replies = [i["text"] for i in items if i.get("type") == "agent_message"]
    if not replies:
        raise RuntimeError("Codex CLI не вернул заключительное сообщение.")
    choices = json.loads(replies[-1])
    if not isinstance(choices, dict) or set(choices) != set(CHOICES) or any(
        not isinstance(choices[k], str) or choices[k] not in allowed for k, allowed in CHOICES.items()
    ):
        raise ValueError("Codex CLI вернул действие за пределами контракта.")
    return choices


def unpack(skill, package):
    if package is None:
        shutil.copytree(ROOT / "skill", skill, ignore=shutil.ignore_patterns("__pycache__"))
        return None
    data = package.read_bytes()
    with ZipFile(BytesIO(data)) as outer, ZipFile(BytesIO(outer.read("electricity-audit.zip"))) as inner:
        for name in SKILL:
            path = skill / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(inner.read(name))
    return hashlib.sha256(data).hexdigest()


def execute(root, destination, model, package, dataset):
    if destination.exists():
        raise FileExistsError(f"Каталог прогона уже существует: {destination}. Укажите новый --out.")
    skill = root / "skill"
    digest = unpack(skill, package)
    source = dataset / "Вход"
    attachments = sorted(source.glob("*.xlsx"))
    event = {"text": "", "attachments": [p.name for p in attachments]}
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    env.pop("GIGACHAT_CREDENTIALS", None)
    started_utc = datetime.now(timezone.utc).isoformat()
    started = time.perf_counter()
    out = root / "result"
    command = [sys.executable, str(skill / "scripts/reconcile.py"), "--save-summary",
               "--output-dir", str(out), *map(str, attachments)]
    calculated = subprocess.run(command, env=env, check=True, capture_output=True, encoding="utf-8")
    summary = json.loads(calculated.stdout)
    brief = model_brief(summary)
    destination.mkdir(parents=True, exist_ok=False)
    shutil.copyfile(out / "Сверка.xlsx", destination / "Сверка.xlsx")
    # Оставляем время на выдачу уже рассчитанной книги и проверку текста.
    remaining = min(45, 55 - (time.perf_counter() - started))
    choices, model_error = None, None
    response = [sys.executable, str(skill / "scripts/response.py"), str(out / "Сверка.json")]
    try:
        if remaining <= 0:
            raise TimeoutError("После расчёта не осталось времени на запрос к модели.")
        choices = choose_actions(root / "model", model, brief, timeout=remaining)
    except (OSError, RuntimeError, ValueError, KeyError) as error:
        model_error = str(error)
        response.append("--facts-only")
    else:
        draft = out / "actions.json"
        draft.write_text(json.dumps(choices), encoding="utf-8")
        response.append(str(draft))
    rendered = subprocess.run(response, env=env, check=True, capture_output=True, encoding="utf-8")
    reply = rendered.stdout.strip()
    seconds = round(time.perf_counter() - started, 3)
    sheets = content(dataset / "Эталон.xlsx")
    problems = reply_errors(reply, sheets, strict_template=True)
    if not exact_body(reply, sheets, "local", fallback=model_error is not None)["passed"]:
        problems.append("Ответ отличается от утверждённых формулировок независимого эталона.")
    if problems:
        raise ValueError(" ".join(problems))
    summary["file"] = "Сверка.xlsx"
    evidence = {"provider": "Codex CLI", "model": model, "started_utc": started_utc, "seconds": seconds,
                "agent_zip_sha256": digest, "event": event, "model_input": brief, "actions": choices,
                "reply": reply, "tool_output": summary}
    evidence["reply_source"] = "facts_only" if model_error is not None else "model"
    if model_error is not None:
        evidence["model_error"] = model_error
    (destination / "run.json").write_text(json.dumps(evidence, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"{destination.name}: {seconds:.3f} с", flush=True)


def compact_evidence(folder, target, dataset):
    """Сохраняет измерения всех завершённых запусков, включая отказы модели."""
    metrics = json.loads((folder / "metrics.json").read_text(encoding="utf-8"))
    if len(metrics["runs"]) != 3:
        raise ValueError("Для протокола нужны измерения трёх запусков.")
    records = []
    for metric in metrics["runs"]:
        log = json.loads((folder / f"run-{metric['run']}/run.json").read_text(encoding="utf-8"))
        records.append({"run": metric["run"], "started_utc": log["started_utc"], "seconds": log["seconds"],
                        "actions": log["actions"], "reply_source": log["reply_source"],
                        "model_error": log.get("model_error"), "exact": metric["exact"], "total": metric["total"],
                        "accuracy": metric["accuracy"], "invented": metric["invented"],
                        "workbook_content_sha256": metric["sha256"],
                        "reply_sha256": hashlib.sha256(log["reply"].encode("utf-8")).hexdigest(), "reply": log["reply"],
                        "observation_errors": metric["observation_errors"]})
    result = {"provider": log["provider"], "model": log["model"], "dataset": dataset.name,
              "agent_zip_sha256": log["agent_zip_sha256"], "event": log["event"],
              "model_input": log["model_input"], "passed": metrics["passed"], "consistent": metrics["consistent"],
              "content_hash_version": metrics["runs"][0]["hash_version"], "runs": records,
              "last_reply": log["reply"]}
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, default=ROOT / "build/harness")
    parser.add_argument("--model", default=MODEL)
    parser.add_argument("--dataset", type=Path, default=ROOT / "fixtures")
    parser.add_argument("--evidence", type=Path, help="записать компактный протокол фактической серии")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--package", type=Path, default=ROOT / "submission/01-agent.zip")
    mode.add_argument("--sources", action="store_true", help="выполнять текущие исходники вместо архива")
    args = parser.parse_args()
    for i in range(1, 4):
        with tempfile.TemporaryDirectory() as temp:
            execute(Path(temp), args.out / f"run-{i}", args.model,
                    None if args.sources else args.package, args.dataset.resolve())
    passed = verify(args.out, True, args.out / "metrics.json", args.dataset)
    if args.evidence:
        compact_evidence(args.out, args.evidence, args.dataset)
    sys.exit(0 if passed else 1)
