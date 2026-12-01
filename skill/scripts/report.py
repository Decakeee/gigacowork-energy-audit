"""Формирование книги и сообщения для сотрудника проверки."""
import os
import tempfile
from collections import Counter
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from rules import NORMAL, OVER, QUERY, decide, indexes

DETAIL = ["ID магазина", "Период", "Потребление, кВт·ч", "Начислено без НДС, руб.",
          "Норматив, кВт·ч", "Норматив, руб.", "Версия норматива", "Отклонение, кВт·ч",
          "Отклонение, % (кВт·ч)", "Отклонение, руб.", "Отклонение, % (руб.)", "Статус", "Обоснование"]
EXCEPTIONS = ["Строка источника", "ID магазина", "Период", "Номер документа", "Статус", "Причина", "Действие"]
LOG = ["Строка источника", "Номер документа", "ID магазина", "Период", "Правило", "Статус", "Основание"]


def sheet(book, title, headers, widths):
    page = book.create_sheet(title)
    page.append(headers)
    page.freeze_panes = "C2"
    page.sheet_view.showGridLines = False
    page.row_dimensions[1].height = 38
    for cell, width in zip(page[1], widths):
        cell.fill = PatternFill("solid", fgColor="204B59")
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        page.column_dimensions[get_column_letter(cell.column)].width = width
    return page


def append(page, values, date_column, reason_column):
    page.append(values)
    row = page[page.max_row]
    for cell in row:
        # Идентификаторы и текст поставщика записываются как текст, включая начальное «=».
        if isinstance(cell.value, str):
            cell.data_type = "s"
        cell.alignment = Alignment(vertical="center", wrap_text=cell.column >= reason_column)
    page.row_dimensions[page.max_row].height = 34
    row[date_column - 1].number_format = "yyyy-mm"
    return row


def create_report(inputs, target, thresholds):
    book = Workbook()
    book.remove(book.active)
    detail = sheet(book, "Отклонения", DETAIL, [17, 14, 21, 22, 18, 19, 17, 20, 19, 19, 19, 30, 66])
    exc = sheet(book, "Реестр исключений", EXCEPTIONS, [16, 18, 14, 20, 30, 45, 54])
    log = sheet(book, "Журнал решений", LOG, [16, 20, 18, 14, 12, 30, 72])
    directory, rates = indexes(inputs["stores"], inputs["norms"])
    seen, counts, reasons = {}, Counter(), Counter()
    flagged = []
    for source in inputs["charges"]:
        result, rule, action = decide(source, directory, rates, seen, thresholds)
        status, reason = result[-2:]
        counts[status] += 1
        row = append(detail, result, 2, 13)
        for col in (3, 4, 5, 6, 8, 10):
            row[col - 1].number_format = '#,##0.00##'
        for col in (9, 11):
            row[col - 1].number_format = "0.00###%"
        if status != NORMAL:
            row[11].fill = PatternFill("solid", fgColor="FFE4B5" if status == OVER else "E0EBEF")
        identity = [source["line"], result[0], result[1], source["doc"]]
        if action:
            append(exc, identity + [status, reason, action], 3, 6)
            reasons["Дубль документа" if rule == 3 and status != QUERY else reason] += 1
        if status == OVER:
            flagged.append(str(source["doc"]))
        append(log, [source["line"], source["doc"], result[0], result[1], rule, status, reason], 4, 7)
    for page in book:
        page.auto_filter.ref = page.dimensions
    target = Path(target)
    target.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=target.parent, suffix=".xlsx", delete=False) as f:
        temp = Path(f.name)
    try:
        book.save(temp)
        os.replace(temp, target)
    finally:
        temp.unlink(missing_ok=True)
        book.close()

    total = sum(counts.values())
    exceptional = sum(n for status, n in counts.items() if status.startswith("Исключение"))
    summary = (f"Проверено строк: {total}. В норме: {counts[NORMAL]}. Превышений: {counts[OVER]}. "
               f"Исключений: {exceptional}. Требуют уточнения: {counts[QUERY]}.")
    notification = (f"Проверьте начисления по документам {', '.join(flagged[:5])}"
                    + (f" и ещё {len(flagged)-5}" if len(flagged) > 5 else "") + "."
                    if flagged else "Превышений по проверенным строкам нет.")
    if exceptional or counts[QUERY]:
        notification += f" В реестре {exceptional + counts[QUERY]} строк для ручной проверки."
    return {"file": str(target), "rows": total, "normal": counts[NORMAL], "exceeded": counts[OVER],
            "exceptions": exceptional, "questions": counts[QUERY], "reasons": dict(reasons),
            "summary": summary, "notification": notification}
