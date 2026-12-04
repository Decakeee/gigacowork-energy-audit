"""Переоценивает сохранённые ответы двух стендов по эталонным книгам без вызова моделей."""
import argparse
import hashlib
import json
from pathlib import Path
import re
import sys

from chat_audit import reply_errors
from exact_reply import exact_body
from verify import ROOT, content, score


DATASETS = {"base": "", "stores": "Магазины", "monthly": "Месяц", "winter": "Зима"}
LINK = "[Сверка.xlsx](Сверка.xlsx)"
CODEX_LOG = "evidence/codex/v1.6.0.json"


def digest(blob):
    return hashlib.sha256(blob).hexdigest()


def read(path):
    return json.loads(path.read_bytes())


def compact(text):
    return " ".join(text.split())


def example_errors(reply, sheets):
    """Сверяет примеры из фиксированного формата локального стенда с журналом и реестром."""
    text = compact(reply)
    errors = []
    links = re.findall(r"\[([^\]]+)\]\(([^)]+)\)", text)
    if links != [("Сверка.xlsx", "Сверка.xlsx")]:
        errors.append("attachment")

    over = [(str(row[1]), compact(str(row[-1])).split(" Месяц:", 1)[0])
            for row in sheets["Журнал решений"][1:] if row[-2] == "Превышение"]
    details = re.findall(r"Отклонения\. Документ (.+?)\. Энергия (.+?Пороги [^.]+\.)", text)
    if over:
        if len(details) != 1 or (details[0][0], "Энергия " + details[0][1]) not in over:
            errors.append("deviation_example")
    elif "Отклонения. Документ " in text:
        errors.append("deviation_example")

    registry = sheets["Реестр исключений"][1:]
    block = re.search(r"Реестр исключений\. (.+?)(?= Черновик уведомления|$)", text)
    if registry:
        reasons = [compact(f"Документ {row[3]} — {str(row[5]).rstrip('.')}. {str(row[6]).rstrip('.')}.")
                   for row in registry]
        # В одном абзаце могут быть примеры по нескольким разным причинам.
        examples = re.findall(r"(?:^| )Документ .+?(?= Документ |$)", block[1]) if block else []
        if not examples or any(not any(item.strip().startswith(reason) for reason in reasons) for item in examples):
            errors.append("registry_example")
    elif block:
        errors.append("registry_example")
    return errors


def edited_replies(reply):
    """Три изолированных искажения на копиях сообщения. Оригинал сохраняет исходные байты."""
    wrong_link = reply.replace(LINK, "[Сверка.xlsx](Другая.xlsx)", 1)
    wrong_amount = re.sub(r"(Отклонения\. Документ [^\n]+? сумма )[\d.,-]+", r"\g<1>99999999", reply, count=1)
    wrong_case = reply.replace("Реестр исключений. Документ ", "Реестр исключений. Документ НЕИЗВЕСТНЫЙ-", 1)
    variants = {"attachment": wrong_link, "deviation_example": wrong_amount, "registry_example": wrong_case}
    if any(value == reply for value in variants.values()):
        raise ValueError("Для контрольной порчи требуется исходный пример каждого вида.")
    return variants


def archived_replies(root, package_sha):
    for group in DATASETS:
        for i in range(1, 4):
            path = root / "evidence/gigachat" / group / f"run-{i}/run.json"
            log = read(path)
            if log["agent_zip_sha256"] != package_sha or log["reply_source"] != "model" or log["provider"] != "GigaChat API":
                raise ValueError(f"{path.name}: журнал не относится к модельному прогону опубликованного архива.")
            yield log["provider"], group, i, log["started_utc"], log["reply"]
    # У каждого запуска есть собственный видимый текст и его отпечаток.
    archive = read(root / CODEX_LOG)
    if archive["agent_zip_sha256"] != package_sha or archive["provider"] != "Codex CLI":
        raise ValueError("Протокол Codex относится к другому архиву или стенду.")
    if [r["run"] for r in archive["runs"]] != [1, 2, 3]:
        raise ValueError("Для переоценки нужны все три исходных запуска Codex.")
    base_book = root / "evidence/gigachat/base/run-1/Сверка.xlsx"
    measured = score(base_book, root / "fixtures/Эталон.xlsx")
    for row in archive["runs"]:
        reply = row["reply"]
        if row["reply_source"] != "model" or row["reply_sha256"] != digest(reply.encode("utf-8")):
            raise ValueError(f"Codex {row['run']}. Полный текст этого ответа не подтверждён его отпечатком.")
        if (archive["content_hash_version"] != measured["hash_version"] or
                row["workbook_content_sha256"] != measured["sha256"] or measured["errors"] or not measured["schema"]):
            raise ValueError(f"Codex {row['run']}. Отпечаток книги не подтверждён базовым отчётом и эталоном.")
        yield archive["provider"], "base", row["run"], row["started_utc"], reply


def review(root=ROOT):
    sha = digest((root / "evidence/v1.6.0/01-agent.zip").read_bytes())
    refs = {group: content(root / "fixtures" / folder / "Эталон.xlsx") for group, folder in DATASETS.items()}
    records = []
    probes = {}
    for provider, group, number, started, reply in archived_replies(root, sha):
        sheets = refs[group]
        strict = provider == "GigaChat API"
        previous = reply_errors(reply, sheets, strict_template=strict)
        additional = example_errors(reply, sheets)
        exact = exact_body(reply, sheets, "local")
        records.append({"provider": provider, "dataset": group, "run": number, "started_utc": started,
                        "reply_sha256": digest(reply.encode("utf-8")),
                        "previous_errors": previous, "additional_errors": additional, "exact_body": exact})
        mutations = {**edited_replies(reply), "invented_conclusion": reply + "\n\nНачисление аннулировано.",
                     "merged_paragraphs": reply.replace("\n\n", "\n", 1),
                     "case_substitution": reply.replace("Проверено строк", "проверено строк", 1)}
        for key, changed in mutations.items():
            probe = probes.setdefault(key, {"total": 0, "caught_previous": 0, "caught_extended": 0, "caught_exact": 0})
            previous_caught = bool(reply_errors(changed, sheets, strict_template=strict))
            probe["total"] += 1
            probe["caught_previous"] += int(previous_caught)
            probe["caught_extended"] += int(key in example_errors(changed, sheets))
            probe["caught_exact"] += int(not exact_body(changed, sheets, "local")["passed"])
    if len({r["started_utc"] for r in records}) != len(records):
        raise ValueError("Вместо разных исходных запусков указан один момент запуска.")
    return {"mode": "переоценка сохранённых ответов", "new_model_calls": 0, "agent_zip_sha256": sha,
            "original_runs": records, "controlled_edits": probes,
            "passed": all(not r["previous_errors"] and not r["additional_errors"] and r["exact_body"]["passed"]
                          for r in records)
            and all(p["caught_exact"] == p["total"] for p in probes.values())
            and all(probes[k]["caught_extended"] == probes[k]["total"] for k in ("attachment", "deviation_example", "registry_example"))}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    group = parser.add_mutually_exclusive_group()
    group.add_argument("--out", type=Path, help="Сохранить результат повторной проверки")
    group.add_argument("--check", type=Path, help="Сверить результат с опубликованным JSON")
    args = parser.parse_args()
    result = review()
    if args.check and result != read(args.check):
        sys.exit("Переоценка расходится с опубликованным протоколом.")
    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_bytes((json.dumps(result, ensure_ascii=False, indent=2) + "\n").encode("utf-8"))
    print(f"Исходных запусков {len(result['original_runs'])}, новых вызовов модели 0.")
    sys.exit(0 if result["passed"] else 1)
