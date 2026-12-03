"""Повторно сверяет исходные байты, параметры и содержимое готовой книги."""
import argparse
from contextlib import ExitStack
import json
from pathlib import Path
import sys
import tempfile
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "skill" / "scripts"))
from inputs import ROLES
from provenance import retrieve
from reconcile import run


def _comment(cell):
    note = cell.comment
    return (note.text, note.author) if note is not None else None


def _link(cell):
    link = cell.hyperlink
    return (link.target, link.location, link.display, link.tooltip) if link is not None else None


def _hidden_areas(sheet):
    rows = {index for index, dimension in sheet.row_dimensions.items() if dimension.hidden}
    columns = {(dim.min, dim.max) for dim in sheet.column_dimensions.values() if dim.hidden}
    return rows, columns


def compare(original, rebuilt):
    errors = []
    total = 0
    checked = 0

    def difference(where, field):
        nonlocal total
        total += 1
        if len(errors) < 20:
            errors.append({"где": where, "различие": field})

    expected = retrieve(rebuilt)
    try:
        supplied = retrieve(original)
    except ValueError as exc:
        difference("Паспорт", str(exc))
    else:
        for key, title in (("config_sha256", "SHA-256 конфигурации"),
                           ("algorithm_sha256", "редакция расчётного ядра")):
            if supplied.get(key) != expected[key]:
                difference("Паспорт", title)
        sources = supplied.get("inputs")
        if not isinstance(sources, dict) or set(sources) != set(ROLES):
            difference("Паспорт", "состав ролей исходных книг")
        else:
            for role, record in expected["inputs"].items():
                other = sources[role]
                if not isinstance(other, dict) or other.get("name") != record["name"]:
                    difference(ROLES[role], "имя исходной книги")
                if not isinstance(other, dict) or other.get("sha256") != record["sha256"]:
                    difference(ROLES[role], "SHA-256 исходных байтов")

    if original.sheetnames != rebuilt.sheetnames:
        difference("Книга", "состав или порядок листов")
    for template in rebuilt:
        if template.title not in original:
            continue
        sheet = original[template.title]
        if (sheet.max_row, sheet.max_column) != (template.max_row, template.max_column):
            difference(template.title, "размер таблицы")
            continue
        if (sheet.sheet_state, sheet.freeze_panes, sheet.auto_filter.ref) != (
            template.sheet_state, template.freeze_panes, template.auto_filter.ref
        ):
            difference(template.title, "видимость, закрепление области или диапазон фильтра")
        if _hidden_areas(sheet) != _hidden_areas(template):
            difference(template.title, "скрытые строки или колонки")
        if set(map(str, sheet.merged_cells.ranges)) != set(map(str, template.merged_cells.ranges)):
            difference(template.title, "объединённые ячейки")
        for left_row, right_row in zip(sheet.iter_rows(), template.iter_rows()):
            for cell, reference in zip(left_row, right_row):
                checked += 1
                where = f"{sheet.title}!{cell.coordinate}"
                if (cell.data_type, cell.value) != (reference.data_type, reference.value):
                    difference(where, "значение, тип или формула")
                if cell.number_format != reference.number_format:
                    difference(where, "числовой формат")
                if _comment(cell) != _comment(reference):
                    difference(where, "текст или автор примечания")
                if _link(cell) != _link(reference):
                    difference(where, "цель или подпись гиперссылки")
    return {"passed": total == 0, "checked_cells": checked, "difference_count": total,
            "differences": errors}


def compare_reports(report, rebuilt_path):
    with ExitStack() as stack:
        original = load_workbook(report, data_only=False)
        stack.callback(original.close)
        rebuilt = load_workbook(rebuilt_path, data_only=False)
        stack.callback(rebuilt.close)
        return compare(original, rebuilt)


def replay(report, files, config=None):
    """Временная пересборка оставляет проверяемый отчёт и вложения на месте."""
    with tempfile.TemporaryDirectory() as temp:
        summary = run(files, Path(temp), config)
        return compare_reports(report, summary["file"])


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--report", required=True, type=Path, help="сохранённый отчёт")
    parser.add_argument("--config", type=Path, help="конфигурация порогов проверяемого запуска")
    parser.add_argument("files", metavar="XLSX", nargs=3, type=Path)
    args = parser.parse_args()
    try:
        result = replay(args.report, args.files, args.config)
    except (OSError, ValueError, BadZipFile, InvalidFileException, KeyError, ParseError) as err:
        result = {"passed": False, "error": str(err)}
    print(json.dumps(result, ensure_ascii=False))
    sys.exit(0 if result["passed"] else 1)
