"""Локальная сверка результатов из пространства заказчика с независимым эталоном."""
import argparse
from datetime import datetime
import hashlib
import json
from pathlib import Path
import sys
from contextlib import closing
from xml.etree.ElementTree import ParseError
from io import BytesIO
from zipfile import BadZipFile, ZipFile
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from chat_audit import reply_errors
from exact_reply import exact_body
from native_delivery import click_outcome, native_filename
from verify import ROOT, content, passes_workbook, score
from replay import ROLES, retrieve
from inputs import read_input
from provenance import ENGINE_FILES, manifest, sha256

MANIFEST = "набор.json"


def snapshot(dataset, config=None):
    """Фиксирует байты входных книг и эталона до выдачи задания оператору."""
    inputs = sorted((dataset/"Вход").glob("*.xlsx"))
    if len(inputs) != 3:
        raise ValueError(f"В каталоге {dataset/'Вход'} должно быть три файла XLSX.")
    hashes = {}
    for path in [*inputs, dataset/"Эталон.xlsx"]:
        digest = hashlib.sha256()
        with path.open("rb") as stream:
            for block in iter(lambda: stream.read(1024 * 1024), b""):
                digest.update(block)
        hashes[path.relative_to(dataset).as_posix()] = digest.hexdigest()
    if config is not None:
        hashes["Параметры расчёта"] = sha256(config.read_bytes())
    return {"version": 1, "sha256": hashes}


def datasets(blind):
    if blind:
        return {"blind": blind}
    return {"base": ROOT/"fixtures", "stores": ROOT/"fixtures/Магазины", "monthly": ROOT/"fixtures/Месяц"}


def prepare(folder, sets, config=None):
    manifests = {group: snapshot(dataset, config) for group, dataset in sets.items()}
    folder.mkdir(parents=True, exist_ok=False)
    for group in sets:
        (folder/group).mkdir()
        (folder/group/MANIFEST).write_text(json.dumps(manifests[group], ensure_ascii=False, indent=2), encoding="utf-8")
        for i in range(1,4):
            task = folder/group/f"run-{i}"
            task.mkdir(parents=True)
            form = {"dataset_manifest":MANIFEST, "task_id":"", "sent_at":"", "file_ready_at":"", "input_text":None,
                    "attachment_names":[], "agent_selected":None, "downloaded_from_chat":None,
                    "attachment_card":None, "first_response_card":None, "confirmation_count":None,
                    "download_attempts":None, "first_click_downloaded":None}
            (task/"наблюдение.json").write_text(json.dumps(form, ensure_ascii=False, indent=2),encoding="utf-8")


def elapsed(form):
    if not all(isinstance(form.get(k), str) for k in ("sent_at", "file_ready_at")):
        raise ValueError("Обе отметки времени должны быть строками ISO 8601.")
    start, end = [datetime.fromisoformat(form[k].replace("Z","+00:00")) for k in ("sent_at","file_ready_at")]
    if start.utcoffset() is None or end.utcoffset() is None:
        raise ValueError("Для обеих отметок времени нужен часовой пояс.")
    return (end-start).total_seconds()


def expected_manifest(dataset, config, package=None):
    sources = {}
    for path in sorted((dataset / "Вход").glob("*.xlsx")):
        raw = path.read_bytes()
        role, _ = read_input(path, content=raw)
        if role in sources:
            raise ValueError(f"Две входные книги имеют роль «{ROLES[role]}».")
        sources[role] = {"name": path.name, "sha256": sha256(raw)}
    if sources.keys() != ROLES.keys():
        raise ValueError("Для сверки паспорта нужны три разные роли входных книг.")
    if package is None:
        return manifest(sources, (config or ROOT / "skill/references/thresholds.json").read_bytes())
    with ZipFile(package) as outer, ZipFile(BytesIO(outer.read("electricity-audit.zip"))) as skill:
        hashes = {n: sha256(skill.read("scripts/" + n).decode("utf-8").replace("\r\n","\n").encode())
                  for n in ENGINE_FILES}
        params = config.read_bytes() if config else skill.read("references/thresholds.json")
    return {"schema": 1, "inputs": sources, "config_sha256": sha256(params),
            "algorithm_sha256": sha256(json.dumps(hashes, sort_keys=True, separators=(",", ":")).encode())}


def verify_receipt(task, card, identity, ready):
    evidence = json.loads((task/"квитанция.json").read_text(encoding="utf-8-sig"))
    if not isinstance(evidence, dict) or not native_filename(card) or evidence.get("download_name") != card:
        raise ValueError("Имя файла в квитанции расходится с карточкой.")
    if not identity or evidence.get("task_id") != identity:
        raise ValueError("Квитанция относится к другой задаче.")
    clicked, downloaded = (datetime.fromisoformat(evidence[k].replace("Z","+00:00"))
                           for k in ("clicked_utc","downloaded_utc"))
    if (any(t.utcoffset() is None for t in (clicked, downloaded, ready))
            or clicked < ready or not 0 <= (downloaded - clicked).total_seconds() <= 120):
        raise ValueError("Время квитанции не подтверждает загрузку после готовности карточки за 120 секунд.")
    data = (task/"Сверка.xlsx").read_bytes()
    if (type(evidence.get("source_bytes")) is not int or len(data) != evidence["source_bytes"]
            or sha256(data) != evidence.get("source_sha256")):
        raise ValueError("Размер или SHA-256 скачанной книги расходятся с квитанцией.")


def inspect(task, dataset, used_ids, used_cards, expected):
    errors = []
    try:
        form = json.loads((task/"наблюдение.json").read_text(encoding="utf-8-sig"))
        if not isinstance(form, dict):
            raise ValueError("Ожидается объект JSON.")
    except (OSError, ValueError) as exc:
        errors.append(f"Не удалось прочитать наблюдение: {exc}")
        form = {}
    identity = form["task_id"].strip() if isinstance(form.get("task_id"), str) else ""
    if "dataset_manifest" in form and not (task.parent/MANIFEST).is_file():
        errors.append("Утерян слепок набора, сохранённый перед запуском.")
    if not identity or identity in used_ids:
        errors.append("Отсутствует уникальный идентификатор задачи.")
    used_ids.add(identity)
    files = sorted(p.name for p in (dataset/"Вход").glob("*.xlsx"))
    names = form.get("attachment_names")
    if (len(files) != 3 or not isinstance(names, list) or not all(isinstance(n,str) for n in names)
            or sorted(names) != files or form.get("input_text") != ""
            or form.get("agent_selected") is not True or form.get("downloaded_from_chat") is not True):
        errors.append("Не подтверждены выбор агента, три вложения, пустой текст и скачивание результата.")
    seconds = None
    try:
        seconds = elapsed(form)
        if not 0 < seconds <= 60:
            errors.append("Время вне интервала (0; 60] секунд.")
    except ValueError as exc:
        errors.append(f"Время не подтверждено: {exc}")
    reference = dataset/"Эталон.xlsx"
    result, origin_ok = None, False
    report = task / "Сверка.xlsx"
    try:
        result = score(report, reference)
        if not passes_workbook(result):
            errors.append("Файл расходится с требованиями к схеме, точности или пропускам.")
        with closing(load_workbook(report, read_only=True)) as book:
            supplied = retrieve(book)
        origin_ok = expected is not None and supplied == expected
        if not origin_ok:
            errors.append("Паспорт отчёта расходится с входными книгами, редакцией ядра или параметрами.")
    except (OSError, ValueError, BadZipFile, InvalidFileException, KeyError, ParseError) as exc:
        errors.append(f"Не удалось подтвердить книгу и её паспорт: {exc}")
    card = form.get("attachment_card")
    received = native_filename(card)
    unique_card = received and card not in used_cards
    if received:
        if not unique_card:
            errors.append("Имя карточки уже встречалось в другой задаче.")
        used_cards.add(card)
    exact = None
    try:
        reply = (task/"ответ.txt").read_bytes().decode("utf-8-sig")
        sheets = content(reference)
        exact = exact_body(reply, sheets, "card")
        errors.extend(reply_errors(reply, sheets, attachment_present=received))
        if not exact["passed"]:
            errors.append("Тело ответа отличается от всех вариантов эталона.")
    except (OSError, ValueError, BadZipFile, InvalidFileException, KeyError, ParseError) as exc:
        errors.append(f"Не удалось проверить текст ответа: {exc}")
    if not received or form.get("first_response_card") is not True:
        errors.append("Не подтверждена штатная карточка книги в первой выдаче.")
    if type(form.get("confirmation_count")) is not int or form["confirmation_count"] != 0:
        errors.append("Не подтверждено выполнение без диалога согласования.")
    clicks = {name: form.get(name) for name in ("download_attempts", "first_click_downloaded")}
    try:
        click_outcome(dict(clicks, retrieval="task_card" if form.get("downloaded_from_chat") is True else "unavailable"))
        if clicks["first_click_downloaded"] is not True or clicks["download_attempts"] != 1:
            errors.append("Получение книги на диск первым кликом не подтверждено.")
    except ValueError as exc:
        errors.append(str(exc))
    receipt_ok = False
    try:
        ready = datetime.fromisoformat(form["file_ready_at"].replace("Z","+00:00"))
        verify_receipt(task, card, identity, ready)
        receipt_ok = True
    except (OSError, ValueError, TypeError, KeyError, AttributeError) as exc:
        errors.append(f"Загрузка не подтверждена квитанцией: {exc}")
    return {"seconds": seconds, "errors": errors, "workbook": result, "receipt_passed": receipt_ok,
            "unique_card": unique_card, "attachment_card": card, "task_id": identity,
            "provenance_passed": origin_ok, "exact_body": exact, **clicks}


def review(folder, sets, config=None, package=None):
    groups, used, cards = {}, set(), set()
    for group, dataset in sets.items():
        manifest_path = folder/group/MANIFEST
        unchanged = None
        input_errors = []
        if manifest_path.exists():
            try:
                before = json.loads(manifest_path.read_text(encoding="utf-8-sig"))
                after = snapshot(dataset, config)
                unchanged = before == after
                if not unchanged:
                    changed = sorted(name for name in set(before["sha256"]) | set(after["sha256"])
                                     if before["sha256"].get(name) != after["sha256"].get(name))
                    input_errors.append("Изменился исходный набор или его слепок: " + ", ".join(changed))
            except (OSError, KeyError, TypeError, ValueError, AttributeError) as exc:
                unchanged = False
                input_errors.append(f"Не удалось подтвердить исходный набор: {exc}")
        else:
            input_errors.append("Отсутствует исходный слепок набора.")
        try:
            expected = expected_manifest(dataset, config, package)
        except (OSError, ValueError, BadZipFile, InvalidFileException, KeyError, ParseError) as exc:
            expected = None
            input_errors.append(f"Не удалось вычислить паспорт по исходным файлам: {exc}")
        runs = []
        for i in range(1,4):
            try:
                run = inspect(folder/group/f"run-{i}", dataset, used, cards, expected)
            except (OSError, ValueError, TypeError, KeyError, SyntaxError, BadZipFile) as exc:
                run = {"errors":[f"Не удалось прочитать материалы: {exc}"]}
            runs.append(run)
        hashes = [r["workbook"]["sha256"] for r in runs if r.get("workbook")]
        stable = len(hashes) == 3 and len(set(hashes)) == 1
        groups[group] = {"consistent":stable, "dataset_unchanged":unchanged, "dataset_errors":input_errors,
                         "passed":stable and not input_errors and all(not r["errors"] for r in runs), "runs":runs}
    return {"technical_pass":bool(groups) and all(g["passed"] for g in groups.values()), "groups":groups}


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    mode = p.add_mutually_exclusive_group(required=True)
    mode.add_argument("--init",type=Path,help="Создать новый каталог для наблюдений")
    mode.add_argument("--check",type=Path,help="Проверить книги, чат и наблюдения")
    p.add_argument("--blind",type=Path,help="Отдельный путь к закрытым Вход/ и Эталон.xlsx заказчика")
    p.add_argument("--config", type=Path, help="Согласованный файл параметров для проверки паспорта")
    p.add_argument("--package", type=Path, help="Установочный ZIP версии, выбранной для проверки")
    args = p.parse_args()
    if args.init:
        prepare(args.init,datasets(args.blind),args.config)
    else:
        report = review(args.check,datasets(args.blind),args.config,args.package)
        out = args.check/"результат-проверки.json"
        out.write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding="utf-8")
        print(f"Техническая проверка: {report['technical_pass']}. Подробности: {out}")
        sys.exit(0 if report["technical_pass"] else 1)
