"""Контрольные прогоны на синтетической пачке с ответом настоящего GigaChat API."""
import argparse
import base64
from datetime import datetime, timezone
from getpass import getpass
from http.client import HTTPSConnection, HTTPException
import json
import os
from pathlib import Path
import ssl
import sys
import time
from uuid import uuid4

from verify import ROOT, verify

sys.path.insert(0, str(ROOT / "skill/scripts"))
from reconcile import run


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


def explain(summary, instructions, access, context):
    message = " ".join([
        "Скрипт навыка уже завершился. Напиши итог по его результату.",
        "Верни только JSON с тремя полями. В summary и notification дословно перенеси одноимённые строки.",
        "В reasons верни массив из трёх названий самых частых причин из входного словаря reasons.",
        "Используй точное написание. Если причин меньше трёх, перечисли все. При равенстве частот выбери любые.",
    ])
    payload = {"model": "GigaChat", "messages": [
        {"role": "system", "content": instructions + "\n" + message},
        {"role": "user", "content": json.dumps(summary, ensure_ascii=False)},
    ], "stream": False}
    return post("api.giga.chat", "/v1/chat/completions",
                {"Authorization": "Bearer " + access, "Content-Type": "application/json"},
                json.dumps(payload, ensure_ascii=False).encode("utf-8"), context)


def chat_reply(raw, summary):
    # Модель иногда оборачивает JSON в Markdown. Проверяем содержание до выдачи ответа.
    if not isinstance(raw, str) or not raw.strip():
        raise ValueError("API вернул пустой текст ответа.")
    text = raw.strip()
    if text.startswith("```") and text.endswith("```"):
        text = text.split("\n", 1)[-1].removesuffix("```").strip()
    result = json.loads(text)
    if not isinstance(result, dict) or any(result.get(k) != summary[k] for k in ("summary", "notification")):
        raise ValueError("Модель изменила итоги или текст уведомления.")
    counts = summary["reasons"]
    reasons = result.get("reasons")
    if not isinstance(reasons, list) or not all(isinstance(s, str) and s in counts for s in reasons):
        raise ValueError("В ответе модели есть неизвестная причина.")
    expected = sorted(counts.values(), reverse=True)[:3]
    if len(set(reasons)) != len(reasons) or sorted((counts[s] for s in reasons), reverse=True) != expected:
        raise ValueError("Модель неверно выделила самые частые причины.")
    items = [f"{s} — {counts[s]}" for s in reasons]
    return "\n\n".join(filter(None, [result["summary"], ", ".join(items),
                                   "Черновик уведомления. " + result["notification"], "[Сверка.xlsx](Сверка.xlsx)"]))


def save(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def series(folder, credentials, context):
    folder.mkdir(parents=True, exist_ok=False)
    inputs = sorted((ROOT / "fixtures/Вход").glob("*.xlsx"))
    instructions = (ROOT / "agent/system-prompt.txt").read_text(encoding="utf-8")
    print(f"Результаты: {folder.resolve()}", flush=True)
    for i in range(1, 4):
        destination = folder / f"run-{i}"
        destination.mkdir()
        started = time.perf_counter()
        evidence = {"provider": "GigaChat API", "started_utc": datetime.now(timezone.utc).isoformat(),
                    "event": {"text": "", "attachments": [p.name for p in inputs]}}
        try:
            summary = run(inputs, destination)
            summary["file"] = "Сверка.xlsx"
            evidence["tool_output"] = summary
            answer = explain(summary, instructions, token(credentials, context), context)
            raw = answer["choices"][0]["message"]["content"]
            evidence.update(model=answer["model"], usage=answer.get("usage"), raw_reply=raw)
            evidence["reply"] = chat_reply(raw, summary)
        except (RuntimeError, ValueError, OSError, HTTPException, IndexError, KeyError, TypeError) as exc:
            # Сохраняем фактический ответ при ошибке формата, без заголовков авторизации.
            save(destination / "failure.json", dict(evidence, error=str(exc), seconds=round(time.perf_counter()-started, 3)))
            raise
        evidence["seconds"] = round(time.perf_counter() - started, 3)
        save(destination / "run.json", evidence)
        print(f"Прогон {i}: {evidence['seconds']} с. {summary['summary']}", flush=True)
    return verify(folder, True, folder / "metrics.json")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, help="Новый каталог серии")
    parser.add_argument("--ca-file", type=Path, help="PEM с сертификатами для этого соединения")
    args = parser.parse_args()
    folder = args.out or ROOT / "build/gigachat" / datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    try:
        ctx = ssl.create_default_context(cafile=args.ca_file)
        key = os.environ.get("GIGACHAT_CREDENTIALS") or getpass("Authorization Key (скрытый ввод): ").strip()
        if not key:
            raise ValueError("Пустой Authorization Key.")
        sys.exit(0 if series(folder, key, ctx) else 1)
    except (RuntimeError, ValueError, OSError, HTTPException, EOFError, IndexError, KeyError, TypeError) as exc:
        sys.exit(f"Серия не завершена: {exc}")
