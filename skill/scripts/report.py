"""Формирование книги и сообщения для сотрудника проверки."""
import os
import re
import tempfile
from collections import Counter
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

from inputs import day, excel_range, label
from provenance import embed
from rules import DUP, NORMAL, OVER, QUERY, decide, exact_sum, exceeds, indexes, plain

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
    # Математически корректная дельта может выйти за диапазон Excel, даже если
    # оба входа допустимы. В этом редком случае оставляем точное текстовое значение.
    rendered = []
    for column, value in enumerate(values, 1):
        if isinstance(value, Decimal) and not excel_range(value):
            if page.title == "Отклонения" and column in (9, 11):
                sign, digits, exponent = value.as_tuple()
                rendered.append(f"{Decimal((sign, digits, exponent + 2)):E}%")
            else:
                rendered.append(f"{value:E}")
        else:
            rendered.append(value)
    page.append(rendered)
    row = [page.cell(excel_row, i) for i in range(1, len(values) + 1)]
    for cell in row:
        # Идентификаторы и текст поставщика записываются как текст, включая начальное «=».
        if isinstance(cell.value, str):
            cell.data_type = "s"
            if isinstance(values[cell.column - 1], Decimal):
                cell.comment = Comment("Число выходит за диапазон Excel. Значение записано текстом.", "Сверка")
        cell.alignment = Alignment(vertical="center", wrap_text=cell.column >= reason_column)
    page.row_dimensions[excel_row].height = max(34, 16 * (1 + len(str(values[-1])) // 62))
    row[date_column - 1].number_format = "yyyy-mm"
    return row


def monthly_checks(decisions, thresholds):
    groups = {}
    conflicts = Counter()
    for _, result, *details in decisions:
        store, period = result[:2]
        if not store or not period:
            continue
        trace = details[-1] if isinstance(details[-1], dict) else {}
        if "conflicting_duplicate" in trace:
            conflicts[store, period] += 1
        if result[-2] != DUP and "duplicate_of" not in trace:
            groups.setdefault((store, period), []).append(result)
    notes, alerts = {}, []
    for (store, period), rows in groups.items():
        valid = [r for r in rows if r[-2] in (NORMAL, OVER)]
        conflicting = conflicts[store, period]
        if (len(rows) < 2 or not valid) and not conflicting:
            continue
        over = None
        note = f"Месяц: сверено {len(valid)} док.; "
        if valid:
            qty = exact_sum(r[2] for r in valid)
            net = exact_sum(r[3] for r in valid)
            nq, nn = valid[0][4:6]
            over = exceeds(qty, nq, thresholds[0]) or exceeds(net, nn, thresholds[1])
            note += (f"энергия {plain(qty)} / {plain(nq)} кВт·ч, "
                     f"сумма {plain(net)} / {plain(nn)} руб. без НДС; ")
            if conflicting:
                note += "по первым строкам " + ("выше порога." if over else "в пределах порога.")
            else:
                note += "порог превышен." if over else "в пределах порога."
        else:
            note += "недостаточно данных для суммы."
        omitted = len(rows) - len(valid)
        if omitted:
            note += f" Вне итога: {omitted}; требуется ручная сверка состава месяца."
        if conflicting:
            note += (f" Расходящихся повторов: {conflicting}. Месячный итог предварительный. "
                     "Сверьте обе строки с первичным документом.")
        notes[store, period] = note
        if over or omitted or conflicting:
            alert = {"store": store, "period": period.strftime("%Y-%m"), "over": over,
                     "omitted": omitted, "note": note}
            if conflicting:
                alert.update(over=None, provisional_over=over, conflicting_repeats=conflicting)
            alerts.append(alert)
    return notes, alerts


def source_note(source, trace):
    """Адреса указывают на фактически использованные строки исходных вложений."""
    lines = []

    def include(title, record):
        if record and "file" in record:
            lines.append(f"{title} — «{record['file']}», лист «{record['sheet']}», строка {record['line']}.")
            lines.extend(record.get("cell_issues", ()))
            if record.get("cached_cells"):
                lines.append("Сохранённые в Excel результаты формул: " + ", ".join(record["cached_cells"]) + ".")

    include("Начисление", source)
    include("Первая копия начисления", trace.get("duplicate_of"))
    include("Магазин", trace.get("store"))
    norm = trace.get("norm")
    include("Норматив", norm)
    if norm and label(norm.get("version")) and day(norm.get("since")):
        lines.append(f"Версия «{label(norm['version'])}» действует с {day(norm['since']):%d.%m.%Y}.")
    for key, title in (("store_candidates", "Магазин-кандидат"), ("norm_candidates", "Норматив-кандидат")):
        candidates = trace.get(key, [])
        for record in candidates[:5]:
            include(title, record)
        if len(candidates) > 5:
            lines.append(f"Других строк-кандидатов: {len(candidates) - 5}.")
    if not lines:
        return None
    note = Comment("\n".join(lines), "Сверка")
    note.width = 440
    note.height = min(360, 28 + 30 * len(lines))
    return note


def link_to_row(cell, sheet_name, row):
    """Внутренний переход сохраняет фактический тип и содержимое ячейки."""
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet_name}'!A{row}")

def cell_category(reason):
    match = re.fullmatch(r"[A-Z]+[0-9]+ \(([^)]+)\): (процентный формат вместо абсолютной величины|пересчёт формулы не завершён)", reason)
    if match:
        title = "Процентный формат" if match[2].startswith("процентный") else "Незавершённый пересчёт"
        return f"{title} в колонке «{match[1]}»"


def create_report(inputs, target, thresholds, manifest=None):
    book = Workbook()
    if manifest is not None:
        embed(book, manifest)
    book.remove(book.active)
    detail = sheet(book, "Отклонения", DETAIL, [17, 14, 21, 22, 18, 19, 17, 20, 19, 19, 19, 30, 66])
    exc = sheet(book, "Реестр исключений", EXCEPTIONS, [16, 18, 14, 20, 30, 45, 54])
    log = sheet(book, "Журнал решений", LOG, [16, 20, 18, 14, 12, 30, 72])
    directory, rates = indexes(inputs["stores"], inputs["norms"], inputs["charges"])
    seen, counts, reasons = {}, Counter(), Counter()
    decisions = []
    for source in inputs["charges"]:
        trace = {}
        decision = decide(source, directory, rates, seen, thresholds, trace=trace)
        decisions.append((source, *decision, trace))
    month_notes, alerts = monthly_checks(decisions, thresholds)
    cell_counts = Counter(cell_category(result[-1]) for _, result, _, action, _ in decisions if action)
    flagged, examples, sample_over = [], {}, ""
    registry_row = 1
    for excel_row, (source, result, rule, action, trace) in enumerate(decisions, 2):
        status, reason = result[-2:]
        counts[status] += 1
        month = month_notes.get((result[0], result[1]), "")
        explain_month = status in (NORMAL, OVER) or "conflicting_duplicate" in trace
        explanation = reason + " " + month if month and explain_month else reason
        row = append(detail, excel_row, result[:-1] + [explanation], 2, 13)
        link_to_row(row[11], log.title, excel_row)
        for col in (3, 4, 5, 6, 8, 10):
            row[col - 1].number_format = '#,##0.00##'
        for col in (9, 11):
            row[col - 1].number_format = "0.00###%"
        if status != NORMAL:
            row[11].fill = PatternFill("solid", fgColor="FFE4B5" if status == OVER else "E0EBEF")
        identity = [source["line"], result[0], result[1], source["doc"]]
        if action:
            registry_row += 1
            exc_row = append(exc, registry_row, identity + [status, reason, action], 3, 6)
            link_to_row(exc_row[0], log.title, excel_row)
            category = "Дубль документа" if status == DUP else reason
            if reason.startswith("Реквизиты:"):
                category = "Расхождение или пропуск реквизитов"
            group = cell_category(reason)
            if group and cell_counts[group] > 1:
                category = group
            reasons[category] += 1
            where = f"Документ {source['doc']}" if source['doc'] is not None else f"Исходная строка {source['line']}"
            examples.setdefault(category, f"{where} — {reason}. {action}")
        if status == OVER:
            flagged.append(str(source["doc"]))
            if not sample_over:
                sample_over = f"Документ {source['doc']}. {reason}"
        log_row = append(log, excel_row, [source["line"], source["doc"], result[0], result[1], rule, status, explanation], 4, 7)
        log_row[0].comment = source_note(source, trace)
        link_to_row(log_row[5], detail.title, excel_row)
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
    exceeded_months = sum(bool(a["over"]) for a in alerts)
    if alerts:
        notification += (f" Месячных превышений по сверенным документам: {exceeded_months}; "
                         f"групп с неполным составом: {sum(bool(a['omitted']) for a in alerts)}.")
        over_groups = [f"{a['store']} ({a['period']})" for a in alerts if a['over']]
        if over_groups:
            notification += " Проверьте месячный итог: " + ", ".join(over_groups[:3]) + "."
    disputed = [f"{a['store']} ({a['period']})" for a in alerts if a.get("conflicting_repeats")]
    if disputed:
        summary += f" Месяцев с конфликтующими копиями: {len(disputed)}."
        notification += (" Месячный итог предварительный. Сопоставьте расходящиеся копии "
                         "с первичным документом: " + ", ".join(disputed[:3])
                         + (f" и ещё {len(disputed)-3}" if len(disputed) > 3 else "") + ".")
    selected = sorted(reasons, key=lambda why: (-reasons[why], why))[:1]
    return {"file": str(target), "rows": total, "normal": counts[NORMAL], "exceeded": counts[OVER],
            "exceptions": exceptional, "questions": counts[QUERY], "reasons": dict(reasons),
            "documents": flagged[:5], "summary": summary, "notification": notification,
            "monthly_alerts": alerts, "example_over": sample_over, "examples_registry": [examples[r] for r in selected]}
