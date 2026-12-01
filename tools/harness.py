"""Три независимых запуска выбранного агента по событию с пустым текстом и тремя вложениями.

Для интеграционного стенда нужны авторизованный Codex CLI, Python и openpyxl.
Скрипт навыка и CI работают также без Codex CLI.
"""
import argparse
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import time

ROOT = Path(__file__).resolve().parents[1]
MODEL = "gpt-6.2-astra"


def execute(root, destination, model):
    if destination.exists():
        raise FileExistsError(f"Каталог прогона уже существует: {destination}. Укажите новый --out.")
    root.mkdir(parents=True)
    shutil.copytree(ROOT / "skill", root / "skill", ignore=shutil.ignore_patterns("__pycache__"))
    shutil.copytree(ROOT / "fixtures" / "Вход", root / "input")
    (root / "result").mkdir()
    event = {"text": "", "attachments": [p.relative_to(root).as_posix() for p in sorted((root / "input").glob("*.xlsx"))]}
    command = [sys.executable, "skill/scripts/reconcile.py", "--output-dir", "result", *event["attachments"]]
    started = time.perf_counter()
    # Обработчик события запускает фиксированную точку входа. Модель получает только результат.
    tool = subprocess.run(command, cwd=root, check=True, capture_output=True, text=True, encoding="utf-8",
                          env=dict(os.environ, PYTHONIOENCODING="utf-8"))
    tool_output = json.loads(tool.stdout)
    instructions = (ROOT / "agent/system-prompt.txt").read_text(encoding="utf-8") + "\n" + (ROOT / "skill/SKILL.md").read_text(encoding="utf-8")
    instructions += ("\nСреда уже применила навык к событию с тремя вложениями. Входной JSON содержит "
                     "пустое поле text и поле skill_result с проверенным выводом запущенного скрипта. "
                     "Сформируй финальный ответ по этим данным, укажи ссылку [Сверка.xlsx](result/Сверка.xlsx). "
                     "Сверка завершена. Дополнительные вызовы инструментов не требуются.")
    cli = shutil.which("codex")
    if not cli:
        raise RuntimeError("Установите и авторизуйте Codex CLI.")
    # Инструкции задаёт конфигурация выбранного агента. В пользовательском событии только вложения.
    call = [cli, "exec", "--ephemeral", "--ignore-user-config", "--skip-git-repo-check",
            "-m", model, "-c", 'model_reasoning_effort="low"', "-c", "developer_instructions="+json.dumps(instructions, ensure_ascii=False),
            "-s", "read-only", "--color", "never", "--json", "-"]
    try:
        proc = subprocess.run(call, cwd=root, input=json.dumps(dict(event, skill_result=tool_output), ensure_ascii=False), capture_output=True,
                              text=True, encoding="utf-8", errors="replace", timeout=150,
                              env=dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1"))
    except subprocess.TimeoutExpired as exc:
        print((exc.stderr or b"")[-1200:].decode("utf-8", errors="replace"), file=sys.stderr)
        raise RuntimeError("За 150 секунд модель не завершила ответ.") from None
    elapsed = round(time.perf_counter()-started, 3)
    records = [json.loads(line) for line in proc.stdout.splitlines() if line.startswith("{")]
    if proc.returncode or not (root/"result/Сверка.xlsx").is_file():
        print(proc.stderr[-1600:], str(records[-5:])[-1400:], file=sys.stderr)
        raise RuntimeError("Стенд не вернул Excel.")
    items = [e.get("item", {}) for e in records if e.get("type") == "item.completed"]
    response = "\n".join(i.get("text", "") for i in items if i.get("type") == "agent_message")
    if not response or "Сверка.xlsx" not in response:
        raise RuntimeError("Ответ модели не содержит ссылку на книгу.")
    destination.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(root/"result/Сверка.xlsx", destination/"Сверка.xlsx")
    # Публикуем только содержательную часть журнала, без локальных путей и служебных идентификаторов.
    response = response.replace(str(root), ".").replace(root.as_posix(), ".")
    result = {"model": model, "seconds": elapsed, "event": event, "command": ["python", *command[1:]],
              "reply": response, "tool_output": tool_output}
    (destination/"run.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"{destination.name}: {elapsed:.3f} с", flush=True)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, default=ROOT/"build/harness")
    parser.add_argument("--model", default=MODEL)
    args = parser.parse_args()
    for i in range(1, 4):
        with tempfile.TemporaryDirectory() as temp:
            execute(Path(temp)/"task", args.out/f"run-{i}", args.model)
