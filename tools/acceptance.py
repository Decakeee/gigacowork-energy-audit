"""Локальная сверка результатов из пространства заказчика с независимым эталоном."""
import argparse
from datetime import datetime
import hashlib
import json
from pathlib import Path
import sys
from contextlib import closing
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from chat_audit import reply_errors
from exact_reply import exact_body
from native_delivery import click_outcome, native_filename
from verify import ROOT, content, passes_workbook, score
from replay import ROLES, retrieve
from inputs import read_input
from provenance import manifest, sha256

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


def expected_manifest(dataset, config):
    sources = {}
    for path in sorted((dataset / "Вход").glob("*.xlsx")):
        raw = path.read_bytes()
        role, _ = read_input(path, content=raw)
        if role in sources:
            raise ValueError(f"Две входные книги имеют роль «{ROLES[role]}».")
        sources[role] = {"name": path.name, "sha256": sha256(raw)}
    if sources.keys() != ROLES.keys():
        raise ValueError("Для сверки паспорта нужны три разные роли входных книг.")
    return manifest(sources, config.read_bytes())


def inspect(task, dataset, used_ids, expected):
    form = json.loads((task/"наблюдение.json").read_text(encoding="utf-8-sig"))
    identity = form["task_id"].strip() if isinstance(form["task_id"], str) else ""
    errors = []
    if "dataset_manifest" in form and not (task.parent/MANIFEST).is_file():
        errors.append("Утерян слепок набора, сохранённый перед запуском.")
    if not identity or identity in used_ids:
        errors.append("Отсутствует уникальный идентификатор задачи.")
    used_ids.add(identity)
    files = sorted(p.name for p in (dataset/"Вход").glob("*.xlsx"))
    if (len(files) != 3 or sorted(form["attachment_names"]) != files or form["input_text"] != ""
            or form["agent_selected"] is not True or form["downloaded_from_chat"] is not True):
        errors.append("Не подтверждены выбор агента, три вложения, пустой текст и скачивание результата.")
    seconds = elapsed(form)
    if not 0 < seconds <= 60:
        errors.append("Время вне интервала (0; 60] секунд.")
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
    reply = (task/"ответ.txt").read_bytes().decode("utf-8-sig")
    sheets = content(reference)
    exact = exact_body(reply, sheets, "card")
    received = native_filename(form.get("attachment_card"))
    errors.extend(reply_errors(reply, sheets, attachment_present=received))
    if not exact["passed"]:
        errors.append("Тело ответа отличается от всех вариантов эталона.")
    if not received or form.get("first_response_card") is not True:
        errors.append("Не подтверждена штатная карточка книги в первой выдаче.")
    if type(form.get("confirmation_count")) is not int or form["confirmation_count"] != 0:
        errors.append("Не подтверждено выполнение без диалога согласования.")
    clicks = {name: form.get(name) for name in ("download_attempts", "first_click_downloaded")}
    try:
        click_outcome(dict(clicks, retrieval="task_card" if form.get("downloaded_from_chat") is True else "unavailable"))
        if clicks["first_click_downloaded"] is not True:
            errors.append("Получение книги на диск первым кликом не подтверждено.")
    except ValueError as exc:
        errors.append(str(exc))
    return {"seconds": seconds, "errors": errors, "workbook": result,
            "provenance_passed": origin_ok, "exact_body": exact, **clicks}


def review(folder, sets, config=None):
    groups, used = {}, set()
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
            expected = expected_manifest(dataset, config or ROOT / "skill/references/thresholds.json")
        except (OSError, ValueError, BadZipFile, InvalidFileException, KeyError, ParseError) as exc:
            expected = None
            input_errors.append(f"Не удалось вычислить паспорт по исходным файлам: {exc}")
        runs = []
        for i in range(1,4):
            try:
                run = inspect(folder/group/f"run-{i}", dataset, used, expected)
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
    args = p.parse_args()
    if args.init:
        prepare(args.init,datasets(args.blind),args.config)
    else:
        report = review(args.check,datasets(args.blind),args.config)
        out = args.check/"результат-проверки.json"
        out.write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding="utf-8")
        print(f"Техническая проверка: {report['technical_pass']}. Подробности: {out}")
        sys.exit(0 if report["technical_pass"] else 1)
