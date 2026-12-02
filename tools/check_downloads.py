"""Проверяет опубликованные файлы, скачанные из карточек GigaCowork, по исходным книгам."""
import argparse
from collections import Counter
from contextlib import ExitStack
from datetime import datetime
import hashlib
import json
from pathlib import Path
import re
import sys
import tempfile
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import load_workbook

from chat_audit import expected_chat, reply_errors
from check_evidence import DATASETS
from replay import compare
from review_replies import example_errors
from verify import ROOT, content, score
from reconcile import run

DIRECTORY = ROOT / "evidence/gigacowork"
PROTOCOL = DIRECTORY / "downloads.json"
DATE_TAGS = {"{http://purl.org/dc/terms/}created", "{http://purl.org/dc/terms/}modified"}
SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def canonical_part(raw, name):
    """Допустимые различия издателя — время файла и сохранение пробелов в прежнем заголовке A1."""
    if re.search(rb"<!--|<!DOCTYPE|<!ENTITY|<\?(?!xml\s)", raw, re.I):
        raise ValueError(f"{name}: посторонняя инструкция или комментарий XML.")
    parser = ET.XMLParser(target=ET.TreeBuilder(insert_comments=True, insert_pis=True))
    root = ET.fromstring(raw, parser=parser)
    if name == "docProps/core.xml":
        for field in root:
            if field.tag in DATE_TAGS:
                datetime.strptime(field.text, "%Y-%m-%dT%H:%M:%SZ")
                field.text = "timestamp"
    if name == "xl/worksheets/sheet1.xml":
        cell = root.find(".//{*}c[@r='A1']/{*}is/{*}t")
        if cell is not None and cell.text == "ID магазина" and cell.get(SPACE) == "preserve":
            del cell.attrib[SPACE]
    return ET.canonicalize(ET.tostring(root, encoding="unicode"), with_comments=True)


def compare_package(path, clean):
    # Полный список частей и их XML проверяются относительно заведомо синтетической книги.
    # Это также проверяет темы, стили, внутренние свойства, имена авторов и внешние ссылки.
    with path.open("rb") as stream:
        magic = stream.read(4)
        stream.seek(-22, 2)
        if magic != b"PK\x03\x04" or stream.read(4) != b"PK\x05\x06":
            raise ValueError(f"{path.name}: лишние данные за пределами частей XLSX.")
    with ZipFile(path) as original, ZipFile(clean) as reference:
        names = original.namelist()
        if sorted(names) != sorted(reference.namelist()):
            raise ValueError(f"{path.name}: отличается состав внутренних частей XLSX.")
        if original.comment or any(p.comment or p.extra for p in original.infolist()):
            raise ValueError(f"{path.name}: посторонние комментарии или дополнительные поля ZIP.")
        created = ET.fromstring(original.read("docProps/core.xml")).find("{http://purl.org/dc/terms/}created")
        for name in names:
            left, right = original.read(name), reference.read(name)
            if left != right and canonical_part(left, name) != canonical_part(right, name):
                raise ValueError(f"{path.name}: содержимое {name} отличается от синтетического расчёта.")
        return {"parts": len(names), "matches_synthetic_package": True, "workbook_created_utc": created.text}


def inspect_download(path, reference, fresh):
    result = score(path, reference)
    minimum = min(value for sheet in result["fields"].values() for value in sheet.values())
    if result["errors"] or not result["schema"] or result["invented"] or result["accuracy"] != 1 or minimum != 1:
        raise ValueError(f"{path}: строки, значения или схема расходятся с независимым эталоном.")
    with ExitStack() as stack:
        original = load_workbook(path, data_only=False)
        stack.callback(original.close)
        rebuilt = load_workbook(fresh, data_only=False)
        stack.callback(rebuilt.close)
        replayed = compare(original, rebuilt)
    if not replayed["passed"]:
        raise ValueError(f"{path}: повторный расчёт расходится со скачанным файлом: {replayed}")
    values = (v for _, v in expected_chat(content(path)))
    raw = path.read_bytes()
    return {
        "sha256": hashlib.sha256(raw).hexdigest(),
        "bytes": len(raw),
        "counts": dict(zip(("rows", "normal", "exceeded", "exceptions", "questions"), values)),
        "score": {"exact": result["exact"], "total": result["total"], "minimum_field_accuracy": minimum,
                  "invented": result["invented"], "content_sha256": result["sha256"]},
        "replay": replayed,
        "package": compare_package(path, fresh),
    }


def inspect_reply(entry, gold):
    reply = entry["reply"]
    if hashlib.sha256(reply.encode("utf-8")).hexdigest() != entry["reply_sha256"]:
        raise ValueError(f"{entry['dataset']}/{entry['run']}: SHA-256 сообщения не совпал.")
    if entry["attachment_card"] != "Сверка.xlsx" or type(entry["seconds"]) is not int or entry["seconds"] <= 0:
        raise ValueError("В наблюдении отсутствует исходная карточка или положительная длительность.")
    errors = reply_errors(reply + "\n" + entry["attachment_card"], gold)
    examples = set(example_errors(reply, gold)) - {"attachment"}
    return {"sha256": entry["reply_sha256"], "strict_template_passed": not errors, "strict_errors": errors,
            "deviation_example_passed": "deviation_example" not in examples,
            "registry_example_passed": "registry_example" not in examples}


def check_collection(collection, directory=DIRECTORY):
    """Числа выводятся из книг. Способ получения и время скачивания фиксирует оператор браузера."""
    observations = {}
    for item in collection:
        key = item["dataset"], item["run"]
        if key in observations or key[0] not in DATASETS or type(key[1]) is not int or key[1] < 1:
            raise ValueError("Повторяющийся или незнакомый идентификатор задачи.")
        if item["retrieval"] not in {"task_card", "recovered_after_followup", "unavailable"}:
            raise ValueError(f"{key}: неизвестный способ получения файла.")
        if item["retrieval"] != "unavailable":
            if not re.fullmatch(r"[\w ()\-]+\.xlsx", item["download_name"]):
                raise ValueError(f"{key}: в публичном журнале должно быть только имя загруженной книги.")
            if datetime.fromisoformat(item["downloaded_utc"]).utcoffset().total_seconds() != 0:
                raise ValueError(f"{key}: дата получения должна быть указана по UTC.")
        if item["retrieval"] == "recovered_after_followup" and (
            not item.get("initial_download_error") or type(item.get("followup_seconds")) is not int
            or item["followup_seconds"] <= 0
        ):
            raise ValueError(f"{key}: для повторной выдачи нужны исходная ошибка и длительность обращения.")
        observations[key] = item
    expected = {(dataset, index) for dataset in DATASETS for index in (1, 2, 3)}
    if not expected.issubset(observations):
        raise ValueError("В журнале отсутствует результат попытки для одного из двенадцати исходных заданий.")
    browser = json.loads((directory / "replies.json").read_text(encoding="utf-8"))
    archive_sha = hashlib.sha256((ROOT / "submission/01-agent.zip").read_bytes()).hexdigest()
    if browser["agent_zip_sha256"] != archive_sha or browser["text"] != "":
        raise ValueError("Архив или исходное пустое сообщение расходится с протоколом браузера.")
    replies = {(entry["dataset"], entry["run"]): entry for entry in browser["runs"]}
    if len(replies) != len(browser["runs"]) or set(replies) != set(observations):
        raise ValueError("Состав задач в протоколе ответов и журнале скачиваний расходится.")
    runs = []
    with tempfile.TemporaryDirectory() as temp:
        for dataset, folder in DATASETS.items():
            fixture = ROOT / "fixtures" / folder
            inputs = sorted((fixture / "Вход").glob("*.xlsx"))
            current = Path(run(inputs, Path(temp) / dataset)["file"])
            gold = content(fixture / "Эталон.xlsx")
            for key, item in sorted(observations.items()):
                if key[0] != dataset:
                    continue
                relative = Path(dataset) / f"run-{key[1]}" / "Сверка.xlsx"
                if item["retrieval"] == "unavailable":
                    if (directory / relative).exists():
                        raise ValueError(f"{relative}: файл присутствует у помеченной недоступной задачи.")
                    continue
                entry = replies[key]
                runs.append({"dataset": dataset, "run": key[1], "file": relative.as_posix(), "ui_seconds": entry["seconds"],
                             "reply": inspect_reply(entry, gold),
                             **inspect_download(directory / relative, fixture / "Эталон.xlsx", current)})
    if {r["file"] for r in runs} != {p.relative_to(directory).as_posix() for p in directory.rglob("*.xlsx")}:
        raise ValueError("В папке доказательств есть незарегистрированная книга.")
    for dataset in DATASETS:
        if len({r["score"]["content_sha256"] for r in runs if r["dataset"] == dataset}) > 1:
            raise ValueError(f"{dataset}: результаты разных задач отличаются.")
    totals = Counter()
    for row in runs:
        totals.update(row["counts"])
    return {
        "agent_zip_sha256": archive_sha,
        "collection": collection,
        "runs": runs,
        "aggregate": {"workbooks": len(runs), "task_card_downloads": sum(r["retrieval"] == "task_card" for r in collection),
                      "recovered_downloads": sum(r["retrieval"] == "recovered_after_followup" for r in collection),
                      "strict_replies_passed": sum(r["reply"]["strict_template_passed"] for r in runs),
                      "deviation_examples_passed": sum(r["reply"]["deviation_example_passed"] for r in runs),
                      "registry_examples_passed": sum(r["reply"]["registry_example_passed"] for r in runs),
                      "ui_within_60_seconds": sum(r["ui_seconds"] <= 60 for r in runs),
                      "exact_rows_across_runs": sum(r["score"]["exact"] for r in runs),
                      "replayed_cells": sum(r["replay"]["checked_cells"] for r in runs), "counts_across_runs": dict(totals)},
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--write-from", type=Path, help="Сохранить новый протокол по отдельному журналу получения")
    args = parser.parse_args()
    try:
        if args.write_from:
            collection = json.loads(args.write_from.read_text(encoding="utf-8-sig"))
            final = check_collection(collection)
            PROTOCOL.write_text(json.dumps(final, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        else:
            stored = json.loads(PROTOCOL.read_text(encoding="utf-8"))
            final = check_collection(stored["collection"])
            if final != stored:
                raise ValueError("Повторная проверка не совпала с опубликованным протоколом.")
        print(json.dumps(final["aggregate"], ensure_ascii=False))
    except (OSError, ValueError, KeyError) as error:
        sys.exit(str(error))
