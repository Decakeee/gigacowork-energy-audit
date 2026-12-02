"""Проверка установленного ZIP на четырёх вариантах одних и тех же трёх выгрузок."""
import argparse
from datetime import date
from decimal import Decimal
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
from zipfile import ZipFile

from openpyxl import Workbook

from chat_audit import expected_chat
from verify import content, score

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "fixtures"
ARCHIVE = ROOT / "submission/01-agent.zip"
ROLES = ("Начисления", "Нормативы", "Магазины")
VARIANTS = {
    "исходный": "Книги из комплекта сдачи, исходные ячейки и заголовки.",
    "филиал": "Переименованы вложения и вкладки, добавлены обложки и пустые листы. "
              "Колонки, файлы и строки справочников переставлены, добавлены посторонние поля.",
    "бухгалтерия": "Альтернативные заголовки с переносами и пробелами, суммы и расход текстом "
                   "с десятичной запятой и разделителями тысяч, даты в русской записи.",
    "печать": "Титул, пустая строка и повторная шапка со сменой порядка колонок. "
              "По одной строке данных скрыто на каждом листе с таблицей.",
}
LABELS = {
    "ID магазина": "  КОД_ТТ  ", "Период (месяц)": "Расчётный\nпериод",
    "Начало периода": "Дата нач.", "Конец периода": "Дата кон.", "Номер документа": "№ документа",
    "Потребление": "Объём потребления, кВт·ч", "Единица измерения": "Ед. изм.",
    "Сумма без НДС": "Начислено без НДС, руб.", "Норматив потребления": "Норматив, кВт·ч",
    "Норматив суммы (руб. без НДС)": "Норматив суммы без НДС", "Версия": "Версия норматива",
    "Действует с": "Дата начала действия", "Название": "Наименование магазина",
    "Лицевой счёт": "Л/с", "Счётчик": "Заводской номер счётчика",
}
QUANTITIES = {"Потребление", "Сумма без НДС", "Норматив потребления", "Норматив суммы (руб. без НДС)"}
COUNTS = ("rows", "normal", "exceeded", "exceptions", "questions")


def exported_value(header, value):
    if isinstance(value, date):
        return value.strftime("%m.%Y" if header == "Период (месяц)" else "%d.%m.%Y")
    if header in QUANTITIES and value is not None:
        return format(Decimal(str(value)), ",f").replace(",", "\u202f").replace(".", ",")
    return value


def prepare_inputs(folder, variant):
    folder.mkdir()
    paths = []
    for role_number, role in enumerate(ROLES):
        original = FIXTURES / "Вход" / f"{role}.xlsx"
        (table,) = content(original).values()
        headers, *rows = table
        path = folder / (original.name if variant == "исходный" else f"Форма {87 - role_number * 13}.xlsx")
        paths.append(path)
        if variant == "исходный":
            shutil.copyfile(original, path)
            if role == "Начисления":
                charge_lines = {i: i for i in range(2, len(rows) + 2)}
            continue

        book = Workbook()
        sheet = book.active
        sheet.title = "Ведомость"
        cover = book.create_sheet("О выгрузке", 0 if role_number != 1 else 1)
        cover.append(["Форма филиала", "Справочная информация"])
        book.create_sheet("Для заметок", 0 if role_number == 1 else 2)
        order = list(range(1, len(headers), 2)) + list(range(0, len(headers), 2))
        names = [LABELS.get(h, h) if variant == "бухгалтерия" else h for h in headers]

        def append_header():
            sheet.append(["Код пакета"] + [names[j] for j in order] + ["Плановая сумма с НДС"])

        if variant == "печать":
            sheet.append(["Отчёт за первый квартал"])
            sheet.append([])
        append_header()
        entries = list(enumerate(rows, 2))
        if role != "Начисления":
            entries.reverse()
        line_map = {}
        for n, (original_line, row) in enumerate(entries):
            if variant == "печать" and n == 4:
                order.reverse()
                append_header()
            values = [exported_value(headers[j], row[j]) if variant == "бухгалтерия" else row[j] for j in order]
            sheet.append(["Сводная поставка"] + values + [9_999_999])
            line_map[original_line] = sheet.max_row
            if variant == "печать" and n == 5:
                sheet.row_dimensions[sheet.max_row].hidden = True
        if role == "Начисления":
            charge_lines = line_map
        book.save(path)
        book.close()
    return (paths if variant == "исходный" else [paths[2], paths[0], paths[1]]), charge_lines


def remap_sheet(rows, lines):
    """Переносит только координаты начислений, включая ссылку на первичный документ у дубля."""
    header = rows[0]
    moved = [header]
    for row in rows[1:]:
        values = list(row)
        for j, field in enumerate(header):
            if field == "Строка источника":
                values[j] = lines[values[j]]
            if field in {"Обоснование", "Причина", "Основание"} and isinstance(values[j], str):
                values[j] = re.sub(r"^Дубль исходной строки (\d+)\b",
                                   lambda m: f"Дубль исходной строки {lines[int(m[1])]}", values[j])
        moved.append(tuple(values))
    return moved


def check_report(report, reference, original_gold, lines):
    # Ожидания берутся из ручной разметки. Меняются только физические адреса исходных строк.
    book = Workbook()
    book.remove(book.active)
    for title, rows in original_gold.items():
        sheet = book.create_sheet(title)
        for row in remap_sheet(rows, lines):
            sheet.append(row)
    book.save(reference)
    book.close()
    result = score(report, reference)
    if not result["schema"] or result["errors"] or result["invented"]:
        raise ValueError(f"{report.parent.name}: расхождение с эталоном: "
                         f"{result['schema_errors']} {result['errors']} "
                         f"(выдуманных значений: {result['invented']})")
    reverse = {physical: original for original, physical in lines.items()}
    normalized = [(title, remap_sheet(rows, reverse)) for title, rows in content(report).items()]
    payload = json.dumps(normalized, ensure_ascii=False, default=lambda v: [type(v).__name__, v.isoformat()])
    return hashlib.sha256(payload.encode()).hexdigest()


def run(archive, workdir):
    snapshot = archive.read_bytes()
    with ZipFile(BytesIO(snapshot)) as outer, ZipFile(BytesIO(outer.read("electricity-audit.zip"))) as skill:
        skill.extractall(workdir / "установленный навык")
    command = workdir / "установленный навык/scripts/reconcile.py"
    gold_path = FIXTURES / "Эталон.xlsx"
    gold = content(gold_path)
    expected_counts = dict(zip(COUNTS, [n for _, n in expected_chat(gold)]))
    checks = []
    baseline = None
    for variant, description in VARIANTS.items():
        folder = workdir / variant
        files, lines = prepare_inputs(folder, variant)
        env = dict(os.environ, PYTHONIOENCODING="utf-8")
        env.pop("PYTHONPATH", None)
        proc = subprocess.run([sys.executable, str(command), "--output-dir", str(folder), *map(str, files)],
                              cwd=folder, env=env, encoding="utf-8", capture_output=True, timeout=90)
        if proc.returncode:
            raise ValueError(f"{variant}: установленный агент завершился с кодом {proc.returncode}: {proc.stderr}")
        observed = json.loads(proc.stdout)
        if {key: observed.get(key) for key in COUNTS} != expected_counts:
            raise ValueError(f"{variant}: счётчики агента расходятся с ручной разметкой")
        digest = check_report(folder / "Сверка.xlsx", folder / "Ожидается.xlsx", gold, lines)
        if baseline is not None and digest != baseline:
            raise ValueError(f"{variant}: значения трёх листов отличаются от исходной редакции")
        baseline = digest
        checks.append({"вариант": variant, "изменения": description, "sha256_деловых_значений": digest})
    dimensions = {name: {"строк": len(rows) - 1, "колонок": len(rows[0]),
                         "проверено ячеек": (len(rows) - 1) * len(rows[0])} for name, rows in gold.items()}
    return {"sha256_архива": hashlib.sha256(snapshot).hexdigest(),
            "sha256_эталона": hashlib.sha256(gold_path.read_bytes()).hexdigest(),
            "проверка_каждой_редакции": dimensions, "счётчики": expected_counts, "прогоны": checks}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--agent", type=Path, default=ARCHIVE, help="Установочный архив агента")
    parser.add_argument("--out", type=Path, help="Сохранить протокол JSON")
    parser.add_argument("--keep-dir", type=Path, help="Новый каталог для сохранения выгрузок, эталонов и отчётов")
    args = parser.parse_args()
    if args.keep_dir:
        workdir = args.keep_dir.resolve()
        workdir.mkdir(parents=True, exist_ok=False)
        evidence = run(args.agent, workdir)
    else:
        with tempfile.TemporaryDirectory() as temp:
            evidence = run(args.agent, Path(temp))
    rendered = json.dumps(evidence, ensure_ascii=False, indent=2) + "\n"
    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(rendered, encoding="utf-8")
    print(rendered, end="")


if __name__ == "__main__":
    main()
