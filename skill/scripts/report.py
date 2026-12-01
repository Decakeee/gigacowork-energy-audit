"""Формирование книги и сообщения для сотрудника проверки."""
import os
import tempfile
from collections import Counter
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from rules import DUP, NORMAL, OVER, QUERY, decide, indexes, plain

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


def append(page, excel_row, values, date_column, reason_column):
    page.append(values)
    row = [page.cell(excel_row, i) for i in range(1, len(values) + 1)]
    for cell in row:
        # Идентификаторы и текст поставщика записываются как текст, включая начальное «=».
        if isinstance(cell.value, str):
            cell.data_type = "s"
        cell.alignment = Alignment(vertical="center", wrap_text=cell.column >= reason_column)
    page.row_dimensions[excel_row].height = max(34, 16 * (1 + len(str(values[-1])) // 62))
    row[date_column - 1].number_format = "yyyy-mm"
    return row


def monthly_checks(decisions, thresholds):
    groups = {}
    for source, result, _, _ in decisions:
        store, period = result[:2]
        if store and period and result[-2] != DUP:
            groups.setdefault((store, period), []).append(result)
    notes, alerts = {}, []
    for (store, period), rows in groups.items():
        valid = [r for r in rows if r[-2] in (NORMAL, OVER)]
        if len(rows) < 2 or not valid:
            continue
        qty, net = sum(r[2] for r in valid), sum(r[3] for r in valid)
        nq, nn = valid[0][4:6]
        over = qty * 100 > nq * (100 + thresholds[0]) or net * 100 > nn * (100 + thresholds[1])
        note = (f"Месяц: сверено {len(valid)} док.; энергия {plain(qty)} / {plain(nq)} кВт·ч, "
                f"сумма {plain(net)} / {plain(nn)} руб. без НДС; "
                + ("порог превышен." if over else "в пределах порога."))
        omitted = len(rows) - len(valid)
        if omitted:
            note += f" Вне итога: {omitted}; требуется ручная сверка состава месяца."
        notes[store, period] = note
        if over or omitted:
            alerts.append({"store": store, "period": period.strftime("%Y-%m"), "over": over,
                           "omitted": omitted, "note": note})
    return notes, alerts


def create_report(inputs, target, thresholds):
    book = Workbook()
    book.remove(book.active)
    detail = sheet(book, "Отклонения", DETAIL, [17, 14, 21, 22, 18, 19, 17, 20, 19, 19, 19, 30, 66])
    exc = sheet(book, "Реестр исключений", EXCEPTIONS, [16, 18, 14, 20, 30, 45, 54])
    log = sheet(book, "Журнал решений", LOG, [16, 20, 18, 14, 12, 30, 72])
    directory, rates = indexes(inputs["stores"], inputs["norms"])
    seen, counts, reasons = {}, Counter(), Counter()
    decisions = [(src, *decide(src, directory, rates, seen, thresholds)) for src in inputs["charges"]]
    month_notes, alerts = monthly_checks(decisions, thresholds)
    flagged, examples, sample_over = [], {}, ""
    registry_row = 1
    for excel_row, (source, result, rule, action) in enumerate(decisions, 2):
        status, reason = result[-2:]
        counts[status] += 1
        month = month_notes.get((result[0], result[1]), "")
        explanation = reason + " " + month if month and status in (NORMAL, OVER) else reason
        row = append(detail, excel_row, result[:-1] + [explanation], 2, 13)
        for col in (3, 4, 5, 6, 8, 10):
            row[col - 1].number_format = '#,##0.00##'
        for col in (9, 11):
            row[col - 1].number_format = "0.00###%"
        if status != NORMAL:
            row[11].fill = PatternFill("solid", fgColor="FFE4B5" if status == OVER else "E0EBEF")
        identity = [source["line"], result[0], result[1], source["doc"]]
        if action:
            registry_row += 1
            append(exc, registry_row, identity + [status, reason, action], 3, 6)
            category = "Дубль документа" if status == DUP else reason
            if reason.startswith("Реквизиты:"):
                category = "Расхождение или пропуск реквизитов"
            reasons[category] += 1
            where = f"Документ {source['doc']}" if source['doc'] is not None else f"Исходная строка {source['line']}"
            examples.setdefault(category, f"{where} — {reason}. {action}")
        if status == OVER:
            flagged.append(str(source["doc"]))
            if not sample_over:
                sample_over = f"Документ {source['doc']}. {reason}"
        append(log, excel_row, [source["line"], source["doc"], result[0], result[1], rule, status, explanation], 4, 7)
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
    exceeded_months = sum(a["over"] for a in alerts)
    if alerts:
        notification += (f" Месячных превышений по сверенным документам: {exceeded_months}; "
                         f"групп с неполным составом: {sum(bool(a['omitted']) for a in alerts)}.")
        over_groups = [f"{a['store']} ({a['period']})" for a in alerts if a['over']]
        if over_groups:
            notification += " Проверьте месячный итог: " + ", ".join(over_groups[:3]) + "."
    selected = sorted(reasons, key=lambda why: (-reasons[why], why))[:1]
    return {"file": str(target), "rows": total, "normal": counts[NORMAL], "exceeded": counts[OVER],
            "exceptions": exceptional, "questions": counts[QUERY], "reasons": dict(reasons),
            "documents": flagged[:5], "summary": summary, "notification": notification,
            "monthly_alerts": alerts, "example_over": sample_over, "examples_registry": [examples[r] for r in selected]}
