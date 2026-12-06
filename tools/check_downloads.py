"""Проверяет опубликованные файлы, скачанные из карточек GigaCowork, по исходным книгам."""
import argparse
from collections import Counter
from contextlib import ExitStack
from datetime import datetime
import hashlib
from io import BytesIO
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

from chat_audit import expected_chat, reply_errors
from check_evidence import DATASETS
from exact_reply import exact_body
from native_delivery import click_outcome, delivery_outcome, native_filename
from provenance import retrieve
from replay import compare
from review_replies import example_errors
from verify import ROOT, content, score
from reconcile import run

DIRECTORY = ROOT / "evidence/gigacowork"
PROTOCOL = DIRECTORY / "downloads.json"
V160_PACKAGE = ROOT / "evidence/v1.6.0/01-agent.zip"
RC1_SHA256 = "73a54703e990959b57f8b11c9a2a5275229ebcf0f5ec774a12b425daecd67dca"
DATE_TAGS = {"{http://purl.org/dc/terms/}created", "{http://purl.org/dc/terms/}modified"}
SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def workbook_basename(name):
    """Допускает реальные имена вложений с точками и пробелами, исключает пути и имена устройств Windows."""
    return (isinstance(name, str) and name.casefold().endswith(".xlsx") and len(name) > 5
            and not re.search(r'[<>:"/\\|?*\x00-\x1f]', name)
            and name.split(".", 1)[0].strip().upper() not in {
                "CON", "PRN", "AUX", "NUL", *("COM" + str(i) for i in range(1, 10)), *("LPT" + str(i) for i in range(1, 10))})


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


def documented_sheet_changes(actual, expected):
    """Проверяет допустимость публикации двух видов диагностированных изменений. Книга остаётся ошибочной."""
    namespace = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    left = ET.fromstring(canonical_part(actual, "xl/worksheets/sheet1.xml"))
    right = ET.fromstring(canonical_part(expected, "xl/worksheets/sheet1.xml"))
    # Обе записи числа по OOXML равнозначны. У текста без краевых пробелов xml:space не меняет значение.
    # Эти различия нормализуются лишь при диагностике уже ошибочной книги; строгая проверка выше сохранена.
    for sheet in (left,right):
        for cell in sheet.findall(".//{*}c"):
            if cell.get("t") is None:
                cell.set("t","n")
            value = cell.find("{*}is/{*}t")
            if value is not None and value.get(SPACE) == "preserve" and (value.text or "").strip() == (value.text or ""):
                del value.attrib[SPACE]
    lookup = {c.get("r"):c for c in left.findall(".//{*}c")}
    changes = []
    for ref in right.findall(".//{*}c"):
        address = ref.get("r")
        observed = lookup.get(address)
        if observed is None:
            continue
        text = observed.find("{*}is/{*}t")
        if text is None:
            continue
        if address == "A1" and ref.findtext("{*}is/{*}t") == "ID магазина" and not text.text:
            field = ref.find("{*}is/{*}t")
            field.text = None
            kind = "empty_store_header"
        elif re.fullmatch(r"B[2-9]\d*|B1\d+", address) and ref.get("t") == "n" and ref.find("{*}v") is not None:
            when = from_excel(float(ref.findtext("{*}v")))
            if not isinstance(when, datetime) or text.text != when.date().isoformat():
                continue
            ref.remove(ref.find("{*}v"))
            ref.set("t","inlineStr")
            field = ET.SubElement(ET.SubElement(ref, namespace+"is"), namespace+"t")
            field.text = text.text
            kind = "excel_date_as_iso_text"
        else:
            continue
        if text.get(SPACE) == "preserve":
            field.set(SPACE,"preserve")
        changes.append({"sheet":"Отклонения","cell":address,"change":kind})
    if not changes or ET.canonicalize(ET.tostring(left,encoding="unicode")) != ET.canonicalize(ET.tostring(right,encoding="unicode")):
        raise ValueError("Первая вкладка содержит дополнительные неподтверждённые изменения.")
    return changes


def compare_package(path, clean, *, record_export_errors=False):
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
        changes = []
        for name in names:
            left, right = original.read(name), reference.read(name)
            if left != right and canonical_part(left, name) != canonical_part(right, name):
                if record_export_errors and name == "xl/worksheets/sheet1.xml":
                    changes = documented_sheet_changes(left, right)
                else:
                    raise ValueError(f"{path.name}: содержимое {name} отличается от синтетического расчёта.")
        return {"parts": len(names), "matches_synthetic_package": not changes,
                "documented_export_changes": changes, "workbook_created_utc": created.text}


def inspect_download(path, reference, fresh, *, record_export_errors=False):
    result = score(path, reference)
    minimum = min(value for sheet in result["fields"].values() for value in sheet.values())
    exact = not result["errors"] and result["schema"] and result["invented"] == 0 and result["accuracy"] == 1 and minimum == 1
    if not record_export_errors and not exact:
        raise ValueError(f"{path}: строки, значения или схема расходятся с независимым эталоном.")
    with ExitStack() as stack:
        original = load_workbook(path, data_only=False)
        stack.callback(original.close)
        rebuilt = load_workbook(fresh, data_only=False)
        stack.callback(rebuilt.close)
        replayed = compare(original, rebuilt)
    if not record_export_errors and not replayed["passed"]:
        raise ValueError(f"{path}: повторный расчёт расходится со скачанным файлом: {replayed}")
    values = (v for _, v in expected_chat(content(path)))
    raw = path.read_bytes()
    package = compare_package(path, fresh, record_export_errors=record_export_errors)
    return {
        "passed": bool(exact and replayed["passed"] and package["matches_synthetic_package"]),
        "sha256": hashlib.sha256(raw).hexdigest(),
        "bytes": len(raw),
        "counts": dict(zip(("rows", "normal", "exceeded", "exceptions", "questions"), values)),
        "score": {"exact": result["exact"], "total": result["total"], "minimum_field_accuracy": minimum,
                  "invented": result["invented"], "content_sha256": result["sha256"],
                  "schema_errors":result["schema_errors"],"source_lines_with_errors":result["source_lines_with_errors"]},
        "replay": replayed,
        "package": package,
    }


def inspect_reply(entry, gold):
    reply = entry["reply"]
    if hashlib.sha256(reply.encode("utf-8")).hexdigest() != entry["reply_sha256"]:
        raise ValueError(f"{entry['dataset']}/{entry['run']}: SHA-256 сообщения не совпал.")
    if type(entry["seconds"]) is not int or entry["seconds"] <= 0:
        raise ValueError("Длительность задачи должна быть положительным числом секунд.")
    if entry["first_response_card"] is not None and type(entry["first_response_card"]) is not bool:
        raise ValueError("Поле первой карточки требует наблюдения true/false либо null.")
    confirmations = entry["confirmation_count"]
    if confirmations is not None and (type(confirmations) is not int or confirmations < 0):
        raise ValueError("Число подтверждений должно быть целым неотрицательным числом либо null.")
    card = entry["attachment_card"]
    if card is not None and not isinstance(card, str):
        raise ValueError("Имя карточки должно быть строкой либо null.")
    native_name = native_filename(card)
    errors = reply_errors(reply, gold, attachment_present=native_name)
    exact = exact_body(reply, gold, "card")
    examples = set(example_errors(reply, gold)) - {"attachment"}
    return {"sha256": entry["reply_sha256"], "exact_body": exact, "native_filename": native_name,
            "first_response_card": entry["first_response_card"], "confirmation_count": confirmations,
            "strict_template_passed": not errors and exact["passed"] and not examples, "strict_errors": errors,
            "deviation_example_passed": "deviation_example" not in examples,
            "registry_example_passed": "registry_example" not in examples}


def replay_inputs(fixture, entry, folder):
    originals = sorted((fixture / "Вход").glob("*.xlsx"))
    names = {path.name for path in originals}
    aliases = entry.get("inputs", {name: name for name in names})
    if (not isinstance(aliases, dict) or set(aliases) != names or len(names) != 3 or
            any(not workbook_basename(v) for v in aliases.values())
            or len({v.casefold() for v in aliases.values()}) != 3):
        raise ValueError("Наблюдение должно однозначно назвать три исходных книги и их имена в задаче.")
    folder.mkdir(parents=True)
    files = []
    for path in originals:
        dest = folder / aliases[path.name]
        shutil.copyfile(path, dest)
        files.append(dest)
    return files


def check_retained_source(directory, runs):
    """Сохраняет независимое подтверждение того, что совпавшее по имени вложение осталось целым."""
    original_receipt = directory/"source-redownload.json"
    kept_source = {}
    if original_receipt.exists():
        receipt = json.loads(original_receipt.read_bytes())
        original = ROOT/"fixtures/Вход/Начисления.xlsx"
        initial = next((r for r in runs if (r["dataset"],r["run"])==("base",4)),None)
        charge_identity = {"name":"Сверка.xlsx","sha256":hashlib.sha256(original.read_bytes()).hexdigest()}
        if (initial is None or initial["input_passport"]["charges"]!=charge_identity or receipt.get("dataset")!="base"
                or receipt.get("run")!=4 or receipt.get("role")!="charges" or receipt.get("original_name")!=original.name
                or receipt.get("name_in_task")!=charge_identity["name"] or receipt.get("sha256")!=charge_identity["sha256"]
                or receipt.get("size_bytes")!=original.stat().st_size or receipt.get("matches_original_and_manifest") is not True
                or not workbook_basename(receipt.get("download_name"))):
            raise ValueError("Повторная загрузка исходного вложения расходится с первоначальными байтами или паспортом base/4.")
        kept_source={"source_redownload":receipt}
    return kept_source


def check_collection(collection, directory=DIRECTORY, *, partial=False, package=V160_PACKAGE):
    """Числа выводятся из книг. Способ получения и время скачивания фиксирует оператор браузера."""
    observations = {}
    for item in collection:
        key = item["dataset"], item["run"]
        if key in observations or key[0] not in DATASETS or type(key[1]) is not int or key[1] < 1:
            raise ValueError("Повторяющийся или незнакомый идентификатор задачи.")
        if item["retrieval"] not in {"task_card", "recovered_after_followup", "unavailable"}:
            raise ValueError(f"{key}: неизвестный способ получения файла.")
        if item["retrieval"] != "unavailable":
            if not workbook_basename(item["download_name"]):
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
    expected.add(("base", 4))
    missing = sorted(expected - set(observations))
    if set(observations) - expected:
        raise ValueError("В выпускной серии присутствует задача вне заранее зафиксированного плана.")
    if missing and not partial:
        raise ValueError("Требуются три попытки на каждом наборе и отдельная четвёртая попытка базы с переименованием.")
    browser = json.loads((directory / "replies.json").read_text(encoding="utf-8"))
    if not observations and (not isinstance(browser.get("not_started_reason"), str) or not browser["not_started_reason"].strip()):
        raise ValueError("Для пустого кандидатного среза укажите наблюдаемую причину отсутствия запусков.")
    package_bytes = package.read_bytes()
    archive_sha = hashlib.sha256(package_bytes).hexdigest()
    packages = (V160_PACKAGE, ROOT / "evidence/v1.6.1/01-agent.zip",
                ROOT / "evidence/v1.6.2/01-agent.zip", ROOT / "evidence/v1.6.3/01-agent.zip",
                ROOT / "submission/01-agent.zip")
    known = {hashlib.sha256(p.read_bytes()).hexdigest() for p in packages if p.is_file()}
    if archive_sha not in known and archive_sha != RC1_SHA256:
        raise ValueError("Для повтора укажите известный установочный ZIP этой серии.")
    if browser["agent_zip_sha256"] != archive_sha or browser["text"] != "":
        raise ValueError("Архив или исходное пустое сообщение расходится с протоколом браузера.")
    replies = {(entry["dataset"], entry["run"]): entry for entry in browser["runs"]}
    if len(replies) != len(browser["runs"]) or set(replies) != set(observations):
        raise ValueError("Состав задач в протоколе ответов и журнале скачиваний расходится.")
    if ("base", 4) in replies and replies["base", 4].get("inputs", {}).get("Начисления.xlsx") != "Сверка.xlsx":
        raise ValueError("Контрольная задача base/4 должна содержать исходные начисления с именем Сверка.xlsx.")
    runs, assessed, seen_cards = [], [], set()
    with tempfile.TemporaryDirectory() as temp:
        installed = Path(temp)/"установленный навык"
        with ZipFile(BytesIO(package_bytes)) as outer, ZipFile(BytesIO(outer.read("electricity-audit.zip"))) as skill:
            skill.extractall(installed)
        for dataset, folder in DATASETS.items():
            fixture = ROOT / "fixtures" / folder
            gold = content(fixture / "Эталон.xlsx")
            for key, item in sorted(observations.items()):
                if key[0] != dataset:
                    continue
                entry = replies[key]
                result = inspect_reply(entry, gold)
                card = entry["attachment_card"]
                if card and card in seen_cards:
                    raise ValueError(f"{key}: одно имя карточки повторилось в независимых задачах.")
                if card:
                    seen_cards.add(card)
                if item["retrieval"] == "task_card" and result["native_filename"]:
                    stem = re.escape(Path(card).stem)
                    if not re.fullmatch(stem + r"(?: \(\d+\))?\.xlsx", item["download_name"]):
                        raise ValueError(f"{key}: скачан файл с другим именем, чем в карточке.")
                assessed.append({"dataset": dataset, "run": key[1], "ui_seconds": entry["seconds"],
                                 **delivery_outcome(result, item["retrieval"]), **click_outcome(item), **result})
                relative = Path(dataset) / f"run-{key[1]}" / "Сверка.xlsx"
                if item["retrieval"] == "unavailable":
                    if (directory / relative).exists():
                        raise ValueError(f"{relative}: файл присутствует у помеченной недоступной задачи.")
                    continue
                task = Path(temp) / dataset / str(key[1])
                inputs = replay_inputs(fixture, entry, task / "вход")
                rebuilt = subprocess.run([sys.executable, "-X", "utf8", str(installed/"scripts/reconcile.py"),
                                          "--output-dir", str(task/"повтор"), *map(str, inputs)], cwd=task, check=True,
                                         capture_output=True, encoding="utf-8", env=dict(os.environ, PYTHONIOENCODING="utf-8"))
                current = Path(json.loads(rebuilt.stdout)["file"])
                with (directory / relative).open("rb") as stream:
                    workbook = load_workbook(stream)
                    try:
                        passport = retrieve(workbook)["inputs"]
                    finally:
                        workbook.close()
                identities = {p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in inputs}
                if len(passport) != 3 or {p["name"]: p["sha256"] for p in passport.values()} != identities:
                    raise ValueError(f"{key}: физические SHA-256 или имена входов расходятся с паспортом.")
                runs.append({"dataset": dataset, "run": key[1], "file": relative.as_posix(), "ui_seconds": entry["seconds"],
                             "input_passport": passport, "reply": result,
                             **inspect_download(directory / relative, fixture / "Эталон.xlsx", current, record_export_errors=True)})
    if {r["file"] for r in runs} != {p.relative_to(directory).as_posix() for p in directory.rglob("*.xlsx")}:
        raise ValueError("В папке доказательств есть незарегистрированная книга.")
    for dataset in DATASETS:
        if len({r["score"]["content_sha256"] for r in runs if r["dataset"] == dataset and r["passed"]}) > 1:
            raise ValueError(f"{dataset}: результаты разных задач отличаются.")
    totals = Counter()
    for row in runs:
        totals.update(row["counts"])
    valid_books = {(r["dataset"],r["run"]) for r in runs if r["passed"]}
    return {
        "agent_zip_sha256": archive_sha,
        **check_retained_source(directory,runs),
        "complete_series": not missing,
        **({"not_started_reason":browser["not_started_reason"]} if not observations else {}),
        "planned_tasks": len(expected),
        "expected_tasks": [{"dataset": group, "run": index} for group, index in sorted(expected)],
        "missing_tasks": [{"dataset": group, "run": index} for group, index in missing],
        "collection": collection,
        "reply_checks": assessed,
        "runs": runs,
        "aggregate": {"workbooks": len(runs), "task_card_downloads": sum(r["retrieval"] == "task_card" for r in collection),
                      "workbooks_passed": len(valid_books),"workbooks_failed":len(runs)-len(valid_books),
                      "recovered_downloads": sum(r["retrieval"] == "recovered_after_followup" for r in collection),
                      "strict_replies_passed": sum(r["strict_template_passed"] for r in assessed),
                      "exact_bodies_passed": sum(r["exact_body"]["passed"] for r in assessed),
                      "first_response_cards": sum(r["native_filename"] and r["first_response_card"] is True for r in assessed),
                      "first_card_downloads": sum(r["first_card_download"] for r in assessed),
                      "download_attempts": (None if any(r["download_attempts"] is None for r in assessed)
                                            else sum(r["download_attempts"] for r in assessed)),
                      "first_click_downloads": sum(r["first_click_downloaded"] is True for r in assessed),
                      "no_confirmations": sum(r["without_confirmation"] for r in assessed),
                      "direct_without_confirmation": sum(r["direct_without_confirmation"] for r in assessed),
                      "body_first_card_without_confirmation": sum(r["direct_without_confirmation"] and r["exact_body"]["passed"]
                                                                 for r in assessed),
                      "full_first_attempt_passed": sum(r["direct_without_confirmation"] and r["first_click_downloaded"] is True
                                                       and r["exact_body"]["passed"] and r["ui_seconds"] <= 60
                                                       and (r["dataset"], r["run"]) in valid_books for r in assessed),
                      "deviation_examples_passed": sum(r["deviation_example_passed"] for r in assessed),
                      "registry_examples_passed": sum(r["registry_example_passed"] for r in assessed),
                      "ui_within_60_seconds": sum(r["ui_seconds"] <= 60 for r in assessed),
                      "exact_rows_across_runs": sum(r["score"]["exact"] for r in runs),
                      "total_rows_across_runs": sum(r["score"]["total"] for r in runs),
                      "replayed_cells": sum(r["replay"]["checked_cells"] for r in runs), "counts_across_runs": dict(totals)},
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--write-from", type=Path, help="Сохранить новый протокол по отдельному журналу получения")
    parser.add_argument("--directory", type=Path, default=DIRECTORY, help="Каталог с replies.json и скачанными книгами")
    parser.add_argument("--package", type=Path, default=V160_PACKAGE, help="Установочный архив соответствующей серии")
    parser.add_argument("--partial", action="store_true", help="Промежуточный отдельный протокол с перечнем отсутствующих задач")
    args = parser.parse_args()
    try:
        if args.write_from:
            collection = json.loads(args.write_from.read_text(encoding="utf-8-sig"))
            final = check_collection(collection, args.directory, partial=args.partial, package=args.package)
            name = "partial-downloads.json" if args.partial else PROTOCOL.name
            (args.directory / name).write_bytes((json.dumps(final, ensure_ascii=False, indent=2) + "\n").encode())
        else:
            name = "partial-downloads.json" if args.partial else PROTOCOL.name
            stored = json.loads((args.directory / name).read_text(encoding="utf-8"))
            if type(stored.get("complete_series")) is not bool:
                raise ValueError("В опубликованном протоколе нет явного признака полноты.")
            final = check_collection(stored["collection"], args.directory, partial=args.partial or not stored["complete_series"],
                                     package=args.package)
            if final != stored:
                raise ValueError("Повторная проверка не совпала с опубликованным протоколом.")
        print(json.dumps(final["aggregate"], ensure_ascii=False))
    except (OSError, ValueError, KeyError) as error:
        sys.exit(str(error))
