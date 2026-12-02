"""Контрольные прогоны на синтетической пачке с ответом настоящего GigaChat API."""
import argparse
import base64
from datetime import datetime, timezone
from getpass import getpass
from http.client import HTTPSConnection, HTTPException
from io import BytesIO
import hashlib
import json
import os
from pathlib import Path
import ssl
import subprocess
import sys
import tempfile
import time
from uuid import uuid4
from zipfile import ZipFile

from verify import ROOT, verify

sys.path.insert(0, str(ROOT / "skill/scripts"))
from reconcile import run
from response import facts, chat_reply, factual_reply


def post(host, path, headers, body, context):
    connection = HTTPSConnection(host, timeout=60, context=context)
    try:
        connection.request("POST", path, body=body, headers={"Accept": "application/json", **headers})
        response = connection.getresponse()
        if response.status != 200:
            raise RuntimeError(f"{host}{path} вернул HTTP {response.status}. Проверьте доступ проекта и квоту.")
        return json.load(response)
    finally:
        connection.close()


def token(credentials, context):
    try:
        decoded = base64.b64decode(credentials, validate=True)
    except (ValueError, TypeError):
        decoded = b""
    if b":" not in decoded:
        raise ValueError("Нужен целиком Authorization Key из настроек проекта GigaChat API.")
    response = post("ngw.devices.sberbank.ru:9443", "/api/v2/oauth",
                    {"Authorization": "Basic " + credentials, "RqUID": str(uuid4()),
                     "Content-Type": "application/x-www-form-urlencoded"},
                    b"scope=GIGACHAT_API_PERS", context)
    return response["access_token"]


def model_brief(summary):
    observed = facts(summary)
    return {"counts": observed["counts"], "reasons": observed["reasons"]}


def explain(summary, instructions, access, context, correction=""):
    brief = model_brief(summary)
    message = (
        "В этом режиме Python уже проверил факты и сам добавит их в итоговый ответ. "
        "Твоя задача — выбрать следующие действия сотрудника для двух разделов. "
        "Верни только JSON с двумя строковыми полями deviations и exceptions. "
        "Допустимые коды для deviations: compare_plan или compare_period. "
        "Для exceptions: verify_source, verify_ids или ask_provider. "
        'Формат: {"deviations":"compare_plan","exceptions":"verify_source"}. '
        "Выбери по входным данным. Дословно сохрани имена полей и кодов."
    )
    if correction:
        message += " Предыдущий черновик отклонён проверкой: " + correction
    payload = {"model": "GigaChat-2", "messages": [
        {"role": "system", "content": instructions + "\n" + message},
        {"role": "user", "content": json.dumps(brief, ensure_ascii=False)},
    ], "stream": False}
    return post("api.giga.chat", "/v1/chat/completions",
                {"Authorization": "Bearer " + access, "Content-Type": "application/json"},
                json.dumps(payload, ensure_ascii=False).encode("utf-8"), context)


def save(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def packaged_command(script, args):
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    env.pop("GIGACHAT_CREDENTIALS", None)
    proc = subprocess.run([sys.executable, str(script), *map(str, args)], capture_output=True,
                          encoding="utf-8", env=env)
    if proc.returncode:
        raise ValueError(proc.stderr.strip() or "Скрипт навыка вернул ошибку.")
    return proc.stdout


def series(folder, credentials, context, dataset=ROOT/"fixtures", skill=None, package_digest=None):
    folder.mkdir(parents=True, exist_ok=False)
    inputs = sorted((dataset / "Вход").glob("*.xlsx"))
    prompt = skill.parent/"system-prompt.txt" if skill else ROOT/"agent/system-prompt.txt"
    instructions = prompt.read_text(encoding="utf-8")
    print(f"Результаты: {folder.resolve()}", flush=True)
    for i in range(1, 4):
        destination = folder / f"run-{i}"
        destination.mkdir()
        started = time.perf_counter()
        evidence = {"provider": "GigaChat API", "started_utc": datetime.now(timezone.utc).isoformat(),
                    "event": {"text": "", "attachments": [p.name for p in inputs]}}
        summary = None
        try:
            if skill:
                evidence["agent_zip_sha256"] = package_digest
                summary = json.loads(packaged_command(skill/"scripts/reconcile.py",
                                     ["--save-summary", "--output-dir", destination, *inputs]))
            else:
                summary = run(inputs, destination)
            summary["file"] = "Сверка.xlsx"
            evidence["tool_output"] = summary
            evidence["model_input"] = model_brief(summary)
            access = token(credentials, context)
            attempts = evidence["attempts"] = []
            correction = ""
            for attempt in range(2):
                answer = explain(summary, instructions, access, context, correction)
                raw = answer["choices"][0]["message"]["content"]
                evidence.update(model=answer["model"], usage=answer.get("usage"), raw_reply=raw)
                record = {"raw_reply": raw, "usage": answer.get("usage")}
                attempts.append(record)
                try:
                    if skill:
                        draft = destination/"draft.json"
                        draft.write_text(raw, encoding="utf-8")
                        evidence["reply"] = packaged_command(skill/"scripts/response.py", [destination/"Сверка.json", draft]).strip()
                    else:
                        evidence["reply"] = chat_reply(raw, summary)
                except ValueError as exc:
                    correction = record["validation_error"] = str(exc)
                    if attempt == 1:
                        raise
                else:
                    break
        except (RuntimeError, ValueError, OSError, HTTPException, IndexError, KeyError, TypeError) as exc:
            # Сохраняем фактический ответ при ошибке формата, без заголовков авторизации.
            if summary is not None:
                evidence["reply_source"] = "facts_only"
                evidence["reply"] = (packaged_command(skill/"scripts/response.py",
                    [destination/"Сверка.json", "--facts-only"]).strip() if skill else factual_reply(summary))
                (destination/"Ответ.txt").write_text(evidence["reply"], encoding="utf-8")
            save(destination / "failure.json", dict(evidence, error=str(exc), seconds=round(time.perf_counter()-started, 3)))
            raise
        evidence["reply_source"] = "model"
        evidence["seconds"] = round(time.perf_counter() - started, 3)
        save(destination / "run.json", evidence)
        print(f"Прогон {i}: {evidence['seconds']} с. {summary['summary']}", flush=True)
    return verify(folder, True, folder / "metrics.json", dataset)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, help="Новый каталог серии")
    parser.add_argument("--ca-file", type=Path, help="PEM с сертификатами для этого соединения")
    parser.add_argument("--both", action="store_true", help="Проверить оба набора из раздела fixtures")
    parser.add_argument("--all", action="store_true", help="Проверить базовый набор, магазины, месяцы и зимнюю пачку")
    parser.add_argument("--dataset", type=Path, help="Один контрольный набор с Вход/ и Эталон.xlsx")
    parser.add_argument("--package", type=Path, help="Запустить скрипты и системный промпт из архива агента")
    args = parser.parse_args()
    if args.dataset and (args.both or args.all):
        parser.error("--dataset выбирает один набор и используется отдельно от --all и --both.")
    folder = args.out or ROOT / "build/gigachat" / datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    try:
        ctx = ssl.create_default_context(cafile=args.ca_file)
        key = os.environ.get("GIGACHAT_CREDENTIALS") or getpass("Authorization Key (скрытый ввод): ").strip()
        if not key:
            raise ValueError("Пустой Authorization Key.")
        with tempfile.TemporaryDirectory() as temp:
            skill, digest = None, None
            if args.package:
                # Из архива извлекаются только известные компоненты выбранной поставки.
                from package import SKILL
                base = Path(temp)
                skill = base/"skill"
                data = args.package.read_bytes()
                digest = hashlib.sha256(data).hexdigest()
                with ZipFile(BytesIO(data)) as outer, ZipFile(BytesIO(outer.read("electricity-audit.zip"))) as inner:
                    (base/"system-prompt.txt").write_bytes(outer.read("system-prompt.txt"))
                    for name in SKILL:
                        path = skill/name
                        path.parent.mkdir(parents=True, exist_ok=True)
                        path.write_bytes(inner.read(name))
            if args.both or args.all:
                folder.mkdir(parents=True, exist_ok=False)
                groups = [("base",ROOT/"fixtures"), ("stores",ROOT/"fixtures/Магазины")]
                if args.all:
                    groups.extend([("monthly", ROOT/"fixtures/Месяц"), ("winter", ROOT/"fixtures/Зима")])
                passed = [series(folder/name, key, ctx, dataset, skill, digest)
                          for name, dataset in groups]
                sys.exit(0 if all(passed) else 1)
            sys.exit(0 if series(folder, key, ctx, args.dataset or ROOT/"fixtures", skill, digest) else 1)
    except (RuntimeError, ValueError, OSError, HTTPException, EOFError, IndexError, KeyError, TypeError) as exc:
        sys.exit(f"Серия не завершена: {exc}")
