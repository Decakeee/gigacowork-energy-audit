"""Воспроизводимая синтетика и независимая построчная разметка специалиста.

Для каждого документа ниже явно указаны правило, вердикт и ожидаемые дельты.
Генератор автономен: исходный код навыка ему не требуется.
"""
import argparse
import calendar
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

CHARGES = ["ID магазина", "Лицевой счёт", "Счётчик", "Период (месяц)", "Начало периода", "Конец периода",
           "Номер документа", "Тип начисления", "Потребление", "Единица измерения", "Тариф",
           "Сумма без НДС", "НДС", "Сумма с НДС"]
NORMS = ["ID магазина", "Период (месяц)", "Норматив потребления", "Единица измерения",
         "Норматив суммы (руб. без НДС)", "Версия", "Действует с", "Описание расчёта"]
STORES = ["ID магазина", "Название", "Лицевой счёт", "Счётчик", "Площадь (м²)", "Режим работы", "Состояние"]
DETAIL = ["ID магазина", "Период", "Потребление, кВт·ч", "Начислено без НДС, руб.", "Норматив, кВт·ч",
          "Норматив, руб.", "Версия норматива", "Отклонение, кВт·ч", "Отклонение, % (кВт·ч)",
          "Отклонение, руб.", "Отклонение, % (руб.)", "Статус", "Обоснование"]
REG = ["Строка источника", "ID магазина", "Период", "Номер документа", "Статус", "Причина", "Действие"]
LOG = ["Строка источника", "Номер документа", "ID магазина", "Период", "Правило", "Статус", "Основание"]
Q = "Требуется уточнение"
OK, ABOVE = "В норме", "Превышение"

# Готовые решения для ловушек. Краткий ключ используется только составителем эталона.
ISSUES = {
    "id": (1, Q, "Нет поля: ID магазина", "Проверить исходную выгрузку."),
    "month": (1, Q, "Нет поля: период", "Проверить исходную выгрузку."),
    "qty": (1, Q, "Нет поля: потребление", "Проверить исходную выгрузку."),
    "store": (2, Q, "Магазин не найден", "Сверить ID со справочником магазинов."),
    "dup": (3, "Исключение: дубль", "Дубль исходной строки 2", "Проверить повтор документа."),
    "recalc": (4, "Исключение: перерасчёт", "Корректировка ранее начисленного периода", "Сверить с исходным документом."),
    "partial": (5, "Исключение: неполный месяц", "Даты покрывают часть календарного месяца", "Проверить дни начисления."),
    "norm": (6, Q, "Нет норматива", "Запросить действующий норматив на этот месяц."),
    "tie": (6, Q, "Неоднозначная версия норматива", "Согласовать единственную действующую запись."),
    "zero": (6, Q, "Некорректный норматив или версия", "Уточнить версию и положительные нормативы."),
    "unit": (7, Q, "Несовпадение или неизвестность единиц", "Проверить единицы энергии в обеих выгрузках."),
    "net": (8, Q, "Некорректная сумма без НДС или потребление", "Проверить исходные числовые поля."),
}

def sample():
    charges, answers, register, log = [], [], [], []

    def case(store, month, qty, net, outcome, expected=None, *, spelling=None, doc=None,
             unit="кВт·ч", kind="основное", start_day=1, end_day=None, no_period=False):
        first = date(2024, month, 1)
        end = end_day or calendar.monthrange(2024, month)[1]
        store_id = f"ТТ-{store:03}" if store else None
        doc = doc or f"Э-{len(charges)+1:03}"
        line = len(charges) + 2
        period = None if no_period else first
        vat = round(net * 0.2, 2) if net is not None else None
        charges.append([spelling or store_id, f"00{store or 0}57", f"С-{store or 0}", period,
                        first.replace(day=start_day), first.replace(day=end), doc, kind, qty, unit,
                        round(net/qty, 6) if net is not None and qty else None, net, vat,
                        round(net + vat, 2) if vat is not None else None])
        energy_fact = None if unit == "кВт" else qty
        if outcome in (OK, ABOVE):
            nq, nn, version, dq, pctq, dn, pctn = expected
            reason = f"Энергия {qty} / {nq} кВт·ч, сумма {net} / {nn} руб. без НДС. Пороги 10% и 10%."
            rule, status = 8, outcome
            calculated = [nq, nn, version, dq, pctq, dn, pctn]
        else:
            rule, status, reason, action = ISSUES[outcome]
            register.append([line, store_id, period, doc, status, reason, action])
            calculated = [None] * 7
        answers.append([store_id, period, energy_fact, net] + calculated + [status, reason])
        log.append([line, doc, store_id, period, rule, status, reason])

    # Январь: база 1000 кВт·ч и 5000 руб. Проценты разметки заданы долями.
    case(1, 1, 1000, 5000, OK, (1000, 5000, "A", 0, 0, 0, 0), spelling=" тт 0001 ")
    case(2, 1, 1100, 5500, OK, (1000, 5000, "A", 100, .1, 500, .1))
    case(3, 1, 1100.01, 5500, ABOVE, (1000, 5000, "A", 100.01, .10001, 500, .1))
    case(4, 1, 1000, 5500.01, ABOVE, (1000, 5000, "A", 0, 0, 500.01, .100002))
    case(5, 1, 0, 0, OK, (1000, 5000, "A", -1000, -1, -5000, -1))
    case(6, 1, 900, 4550, OK, (1000, 5000, "A", -100, -.1, -450, -.09))
    case(1, 1, 1000, 5000, "dup", doc="Э-001", spelling="ТТ-01")
    case(7, 1, -30, -150, "recalc", kind="перерасчёт", start_day=15)
    case(8, 1, 700, 3500, "partial", start_day=10)
    case(9, 1, 900, 4500, "unit", unit="кВт")
    # Февраль: 29 дней. Для магазина 1 новая версия действует ровно с 1 февраля.
    case(1, 2, 902, 4510, OK, (820, 4100, "B", 82, .1, 410, .1))
    case(2, 2, 900, 4000, ABOVE, (800, 4000, "A", 100, .125, 0, 0))
    case(3, 2, 800, 4401, ABOVE, (800, 4000, "A", 0, 0, 401, .10025))
    case(4, 2, 800, 4000, "partial", end_day=28)
    case(5, 2, 800, 4000, "unit")
    case(6, 2, 800, None, "net")
    case(None, 2, 800, 4000, "id")
    case(7, 2, 800, 4000, "month", no_period=True)
    case(8, 2, None, 4000, "qty")
    case(99, 2, 800, 4000, "store")
    # Март: норматив отсутствует, только будущий, конфликтует или равен нулю.
    case(1, 3, 900, 4500, OK, (900, 4500, "A", 0, 0, 0, 0))
    case(2, 3, 990, 4950, OK, (900, 4500, "A", 90, .1, 450, .1))
    case(3, 3, 900, 4500, "norm")
    case(4, 3, 900, 4500, "norm")
    case(5, 3, 900, 4500, "tie")
    case(6, 3, 900, 4500, "zero")
    case(7, 3, 1080, 5400, ABOVE, (900, 4500, "A", 180, .2, 900, .2))
    case(8, 3, 810, 4050, OK, (900, 4500, "A", -90, -.1, -450, -.1), unit="кВт*ч")

    stores = [[f"ТТ-{i:03}", "Лавка «" + name + "»", f"00{i}57", f"С-{i}", 90 + 8*i, "09–21", "работает"]
              for i, name in enumerate(("Лён", "Ручей", "Липа", "Облако", "Ирис", "Лист", "Берег", "Сосна", "Склон"), 1)]
    norms = []
    for month, base in [(1, 1000), (2, 800), (3, 900)]:
        for i in range(1, 10):
            if (i, month) == (3, 3):
                continue
            since = date(2024, 3, 2) if (i, month) == (4, 3) else date(2023, 12, 1)
            unit = "кВт" if (i, month) == (5, 2) else "кВт·ч"
            nq = 0 if (i, month) == (6, 3) else base
            norms.append([f"тт.{i}", date(2024, month, 1), nq, unit, base*5, "A", since, "Сезонный план магазина"])
    for i, month, qty, ver, since in [(1, 2, 820, "B", date(2024, 2, 1)), (1, 2, 700, "C", date(2024, 2, 2)),
                                      (5, 3, 950, "B", date(2023, 12, 1))]:
        norms.append([f"ТТ_{i:03}", date(2024, month, 1), qty, "кВт·ч", qty*5, ver, since, "Уточнённая версия"])
    return charges, norms, stores, answers, register, log


def workbook(path, sheets):
    book = Workbook()
    book.remove(book.active)
    for name, headers, rows in sheets:
        page = book.create_sheet(name)
        page.append(headers)
        for row in rows:
            page.append(row)
        page.freeze_panes = "B2"
        page.auto_filter.ref = page.dimensions
        page.sheet_view.showGridLines = False
        for cell in page[1]:
            cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
            cell.fill = PatternFill("solid", fgColor="204B59")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            data = [str(r[cell.column-1] or "") for r in rows]
            width = min(74, max([len(cell.value)+4, 15] + [len(s)+3 for s in data]))
            page.column_dimensions[get_column_letter(cell.column)].width = width
        page.row_dimensions[1].height = 32
        for row in page.iter_rows(min_row=2):
            for cell in row:
                header = headers[cell.column-1]
                if isinstance(cell.value, date):
                    cell.number_format = "yyyy-mm" if "Период" in header else "yyyy-mm-dd"
                if "%" in header:
                    cell.number_format = "0.00###%"
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            longest = max((len(str(cell.value or "")) for cell in row), default=0)
            page.row_dimensions[row[0].row].height = max(34, 16 * (1 + longest // 62))
    path.parent.mkdir(parents=True, exist_ok=True)
    book.save(path)


def generate(folder):
    charges, norms, stores, answers, register, log = sample()
    for title, headers, rows in [("Начисления", CHARGES, charges), ("Нормативы", NORMS, norms), ("Магазины", STORES, stores)]:
        workbook(folder/"Вход"/(title+".xlsx"), [(title, headers, rows)])
    workbook(folder/"Эталон.xlsx", [("Отклонения", DETAIL, answers), ("Реестр исключений", REG, register),
                                    ("Журнал решений", LOG, log)])


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, default=Path(__file__).parent)
    generate(parser.parse_args().out)
