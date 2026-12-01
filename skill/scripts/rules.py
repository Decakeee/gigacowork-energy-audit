"""Порядок правил соответствует таблице бизнес-требований."""
import calendar
from collections import defaultdict
from datetime import date
from decimal import Decimal

from inputs import day, energy, identifier, label, number, words

QUERY = "Требуется уточнение"
NORMAL = "В норме"
OVER = "Превышение"
DUP = "Исключение: дубль"
RECALC = "Исключение: перерасчёт"
PARTIAL = "Исключение: неполный месяц"


def plain(value):
    return format(value, "f").rstrip("0").rstrip(".") if "." in format(value, "f") else format(value, "f")


def indexes(stores, norms):
    directory, rates = defaultdict(list), defaultdict(list)
    for row in stores:
        directory[identifier(row["id"])].append(row)
    for row in norms:
        rates[identifier(row["id"]), day(row["period"], month=True)].append(row)
    return directory, rates


def decide(row, directory, rates, seen, thresholds):
    raw = label(row["id"])
    store = identifier(raw)
    period = day(row["period"], month=True)
    qty, net = number(row["qty"]), number(row["net"])
    known_ids = directory.get(store, [])
    display = label(known_ids[0]["id"]) if store and len(known_ids) == 1 else raw or None
    values = [display, period, qty if energy(row["unit"]) else None, net] + [None] * 7

    def result(rule, status, reason, action=""):
        return values + [status, reason], rule, action

    for valid, field, raw_value in [(store, "ID магазина", row["id"]), (period, "период", row["period"]),
                                    (qty is not None, "потребление", row["qty"])]:
        if not valid:
            reason = ("Некорректное поле: " if label(raw_value) else "Нет поля: ") + field
            return result(1, QUERY, reason, "Проверить исходную выгрузку.")
    if len(known_ids) != 1:
        reason = "Магазин не найден" if not known_ids else "Неоднозначный ID магазина"
        return result(2, QUERY, reason, "Сверить ID со справочником магазинов.")

    doc, kind = words(row["doc"]), words(row["type"])
    if not doc or not kind:
        return result(3, QUERY, "Нет номера документа или типа начисления", "Уточнить реквизиты документа.")
    key = store, period, doc, kind
    if key in seen:
        return result(3, DUP, f"Дубль исходной строки {seen[key]}", "Проверить повтор документа.")
    seen[key] = row["line"]
    if kind == "перерасчет":
        return result(4, RECALC, "Корректировка ранее начисленного периода", "Сверить с исходным документом.")
    if kind != "основное":
        return result(4, QUERY, "Неизвестный тип начисления", "Уточнить состав начисления.")

    start, end = day(row["start"]), day(row["end"])
    last = date(period.year, period.month, calendar.monthrange(period.year, period.month)[1])
    if not start or not end or start > end or start < period or end > last:
        return result(5, QUERY, "Некорректные границы периода", "Проверить даты в документе.")
    if start != period or end != last:
        return result(5, PARTIAL, "Даты покрывают часть календарного месяца", "Проверить дни начисления.")

    # Номер счёта и заводской номер сохраняют ведущие нули и разделители.
    issues = []
    for key, title in (("account", "лицевой счёт"), ("meter", "счётчик")):
        actual = label(row.get(key)).casefold()
        expected = label(known_ids[0].get(key)).casefold()
        if not actual and not expected:
            issues.append(title + " отсутствует в начислении и справочнике")
        elif not actual or not expected:
            issues.append(title + " отсутствует " + ("в начислении" if not actual else "в справочнике"))
        elif actual != expected:
            issues.append(title + " отличается от справочника")
    if issues:
        return result(2, QUERY, "Реквизиты: " + ", ".join(issues),
                      "Сверить реквизиты с договором и актом установки или замены счётчика на дату начисления.")

    candidates = rates.get((store, period), [])
    dated = [(day(n["since"]), n) for n in candidates]
    if any(d is None for d, _ in dated):
        return result(6, QUERY, "Неизвестна дата действия норматива", "Уточнить дату действия версии.")
    eligible = [(d, n) for d, n in dated if d <= period]
    if not eligible:
        return result(6, QUERY, "Нет норматива", "Запросить действующий норматив на этот месяц.")
    latest = max(d for d, _ in eligible)
    active = [n for d, n in eligible if d == latest]
    if len(active) != 1:
        return result(6, QUERY, "Неоднозначная версия норматива", "Согласовать единственную действующую запись.")
    norm = active[0]
    nq, nn = number(norm["norm_qty"]), number(norm["norm_net"])
    if not label(norm["version"]) or nq is None or nn is None or nq <= 0 or nn <= 0:
        return result(6, QUERY, "Некорректный норматив или версия", "Уточнить версию и положительные нормативы.")
    if not energy(row["unit"]) or not energy(norm["unit"]):
        return result(7, QUERY, "Несовпадение или неизвестность единиц", "Проверить единицы энергии в обеих выгрузках.")
    if net is None or net < 0 or qty < 0:
        return result(8, QUERY, "Некорректная сумма без НДС или потребление", "Проверить исходные числовые поля.")

    dq, dn = qty - nq, net - nn
    # Сравнение произведений сохраняет точную границу до округления процентов для вывода.
    flagged = dq * 100 > nq * thresholds[0] or dn * 100 > nn * thresholds[1]
    values[4:11] = [nq, nn, label(norm["version"]), dq, dq / nq, dn, dn / nn]
    reason = (f"Энергия {plain(qty)} / {plain(nq)} кВт·ч, "
              f"сумма {plain(net)} / {plain(nn)} руб. без НДС. "
              f"Пороги {plain(thresholds[0])}% и {plain(thresholds[1])}%.")
    return result(8, OVER if flagged else NORMAL, reason)
