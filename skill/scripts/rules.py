"""Порядок правил соответствует таблице бизнес-требований."""
import calendar
import unicodedata
from collections import defaultdict
from datetime import date
from decimal import Decimal, localcontext
from fractions import Fraction
from typing import NamedTuple, Optional

from inputs import day, energy, identifier, label, number, words

QUERY = "Требуется уточнение"
NORMAL = "В норме"
OVER = "Превышение"
DUP = "Исключение: дубль"
RECALC = "Исключение: перерасчёт"
PARTIAL = "Исключение: неполный месяц"


def plain(value):
    if value == 0:
        return "0"
    text = format(value, "f")
    return text.rstrip("0").rstrip(".") if "." in text else text


def exact_sum(values):
    """Складывает десятичные факты, сохраняя значимые разряды самого мелкого слагаемого."""
    numbers = [Decimal(v) for v in values if v != 0]
    if not numbers:
        return Decimal(0)
    widest = max(n.adjusted() for n in numbers) - min(n.as_tuple().exponent for n in numbers) + 1
    with localcontext() as ctx:
        # Дополнительные разряды достаточны для переноса при сложении всех документов.
        ctx.prec = max(1, widest + len(str(len(numbers))))
        return sum(numbers, Decimal(0))


def exceeds(actual, reference, threshold):
    """Строгое сравнение исходных чисел, независимо от точности контекста Decimal."""
    return Fraction(actual) * 100 > Fraction(reference) * (100 + Fraction(threshold))


def document_key(value):
    """Сохраняет ведущие нули, букву Ё и символ № в номере документа."""
    return " ".join(unicodedata.normalize("NFC", label(value)).lower().split())


def identity_key(value):
    """Лицевой счёт и заводской номер сохраняют внутренние пробелы, разделители и нули."""
    return unicodedata.normalize("NFC", label(value)).lower()


def comparable(value, parse):
    """Само значение при удачном разборе, иначе исходное написание для проверки копий."""
    parsed = parse(value)
    return label(value) if parsed is None else parsed


def unit_key(value):
    return "кВт·ч" if energy(value) else words(value)


def different_fields(first, repeat):
    """Фиксирует расхождения в полях, влияющих на решение по повторному документу."""
    fields = (("qty", "потребление", number), ("net", "сумма без НДС", number),
              ("unit", "единица измерения", unit_key), ("start", "начало периода", day),
              ("end", "конец периода", day), ("account", "лицевой счёт", identity_key),
              ("meter", "счётчик", identity_key))
    return [title for field, title, parse in fields
            if comparable(first.get(field), parse) != comparable(repeat.get(field), parse)]


class ActiveNorm(NamedTuple):
    """Действующая запись либо основание, по которому назначить норматив нельзя."""
    row: Optional[dict]
    reason: str = ""
    action: str = ""
    candidates: tuple = ()


MISSING_NORM = ActiveNorm(None, "Нет норматива", "Запросить действующий норматив на этот месяц.")
RECALCULATE = "Пересчитайте и сохраните исходную книгу, затем повторите сверку."


def norm_values(row):
    return (label(row["version"]), unit_key(row["unit"]),
            comparable(row["norm_qty"], number), comparable(row["norm_net"], number))


def select_norm(period, rows):
    """Выбирает норматив один раз на магазин и месяц, до обработки документов."""
    dated = [(day(row["since"]), row) for row in rows]
    if any(since is None for since, _ in dated):
        stale = [row for since, row in dated if since is None and "since" in row.get("stale_formulas", {})]
        if stale:
            return ActiveNorm(None, stale[0]["stale_formulas"]["since"], RECALCULATE, tuple(stale))
        return ActiveNorm(None, "Неизвестна дата действия норматива", "Уточнить дату действия версии.",
                          tuple(row for since, row in dated if since is None))
    eligible = [(since, row) for since, row in dated if since <= period]
    if not eligible:
        return MISSING_NORM
    latest = max(since for since, _ in eligible)
    active = [row for since, row in eligible if since == latest]
    if len(active) > 1:
        variants = {norm_values(row) for row in active}
        if len(variants) > 1:
            return ActiveNorm(None, "Неоднозначная версия норматива",
                              "Согласовать единственную действующую запись.", tuple(active))
    # Копии одной редакции эквивалентны по всем полям расчёта. Для ссылки
    # используем первую физическую строку, в том числе при перестановке массива.
    return ActiveNorm(min(active, key=lambda row: row.get("line", 0)))


def indexes(stores, norms, charges=()):
    directory, rates, unknown = defaultdict(list), defaultdict(list), defaultdict(list)
    for row in stores:
        directory[identifier(label(row["id"]))].append(row)
    for row in norms:
        period = day(row["period"], month=True)
        store = identifier(row["id"])
        if period is None:
            unknown[store].append((day(row["since"]), row))
        else:
            rates[store, period].append(row)
    if unknown:
        for row in charges:
            store, period = identifier(row["id"]), day(row["period"], month=True)
            if store in unknown and period is not None:
                rates.setdefault((store, period), [])
    selected = {}
    for (store, period), rows in rates.items():
        active = select_norm(period, rows)
        current = active.row
        since = day(current["since"]) if current else None
        candidates = [r for effective, r in unknown.get(store, ())
                      if (effective is None or effective <= period)
                      and (not current or effective is None or effective >= since)
                      and (not current or norm_values(r) != norm_values(current))]
        if candidates:
            first = candidates[0]
            where = f"«{first.get('file', 'Нормативы')}», лист «{first.get('sheet', '')}», {first.get('period_cell', first.get('line', ''))}"
            issue = first.get("stale_formulas", {}).get("period")
            reason = f"Не определён период возможного норматива: {where}"
            active = ActiveNorm(None, f"{reason}. {issue}" if issue else reason,
                                RECALCULATE if issue else "Проверьте период в таблице нормативов и повторите сверку.",
                                tuple(candidates + ([current] if current else list(active.candidates))))
        selected[store, period] = active
    return directory, selected


def decide(row, directory, rates, seen, thresholds, trace=None):
    raw = label(row["id"])
    store = identifier(raw)
    period = day(row["period"], month=True)
    qty, net = number(row["qty"]), number(row["net"])
    known_ids = directory.get(store, [])
    display = label(known_ids[0]["id"]) if store and len(known_ids) == 1 else raw or None
    values = [display, period, qty if energy(row["unit"]) else None, net] + [None] * 7

    def result(rule, status, reason, action=""):
        return values + [status, reason], rule, action

    def question(rule, source, fields, reason, action):
        # Диагностика формулы относится только к полям текущего правила.
        errors = source.get("stale_formulas", {})
        relevant = [errors[key] for key in fields if key in errors]
        return result(rule, QUERY, "; ".join(relevant) if relevant else reason,
                      RECALCULATE if relevant else action)

    # Правило 1 определяет статус неполной строки. Однако четыре поля ключа
    # могут быть известны: такой документ уже встречался, даже без потребления.
    doc, kind = document_key(row["doc"]), words(row["type"])
    first, differences = None, []
    if store and period and len(known_ids) == 1 and doc and kind:
        key = store, period, doc, kind
        first = seen.get(key)
        if first is None:
            seen[key] = row
        else:
            differences = different_fields(first, row)
            if trace is not None:
                trace["duplicate_of"] = first
                if differences:
                    trace["conflicting_duplicate"] = first

    for valid, field, key in [(store, "ID магазина", "id"), (period, "период", "period"),
                              (qty is not None, "потребление", "qty")]:
        if not valid:
            reason = ("Некорректное поле: " if label(row[key]) else "Нет поля: ") + field
            reason = row.get("measure_issues", {}).get(key, reason)
            if differences:
                reason += f". Совпадает ключ исходной строки {first['line']}. Различаются поля: " + ", ".join(differences)
                return result(1, QUERY, reason,
                              "Сопоставить обе строки с первичным документом и уточнить верные значения.")
            return question(1, row, (key,), reason, "Проверить исходную выгрузку.")
    if len(known_ids) != 1:
        if trace is not None and known_ids:
            trace["store_candidates"] = known_ids
        reason = "Магазин не найден" if not known_ids else "Неоднозначный ID магазина"
        return result(2, QUERY, reason, "Сверить ID со справочником магазинов.")
    if trace is not None:
        trace["store"] = known_ids[0]

    if not doc or not kind:
        return question(3, row, ("doc", "type"), "Нет номера документа или типа начисления",
                        "Уточнить реквизиты документа.")
    if first is not None:
        reason = f"Дубль исходной строки {first['line']}"
        if differences:
            return result(3, DUP, reason + ". Различаются поля: " + ", ".join(differences),
                          "Сопоставить обе строки с первичным документом и уточнить верные значения.")
        return result(3, DUP, reason, "Проверить повтор документа.")
    if kind == "перерасчет":
        return result(4, RECALC, "Корректировка ранее начисленного периода", "Сверить с исходным документом.")
    if kind != "основное":
        return result(4, QUERY, "Неизвестный тип начисления", "Уточнить состав начисления.")

    start, end = day(row["start"]), day(row["end"])
    last = date(period.year, period.month, calendar.monthrange(period.year, period.month)[1])
    if not start or not end or start > end or start < period or end > last:
        return question(5, row, ("start", "end"), "Некорректные границы периода",
                        "Проверить даты в документе.")
    if start != period or end != last:
        return result(5, PARTIAL, "Даты покрывают часть календарного месяца", "Проверить дни начисления.")

    # Номер счёта и заводской номер сохраняют ведущие нули и разделители.
    if known_ids[0].get("stale_formulas"):
        return result(2, QUERY, "; ".join(known_ids[0]["stale_formulas"].values()), RECALCULATE)
    issues = []
    for key, title in (("account", "лицевой счёт"), ("meter", "счётчик")):
        actual = identity_key(row.get(key))
        expected = identity_key(known_ids[0].get(key))
        if not actual and not expected:
            issues.append(title + " отсутствует в начислении и справочнике")
        elif not actual or not expected:
            issues.append(title + " отсутствует " + ("в начислении" if not actual else "в справочнике"))
        elif actual != expected:
            issues.append(title + " отличается от справочника")
    if issues:
        return question(2, row, ("account", "meter"), "Реквизиты: " + ", ".join(issues),
                        "Сверить реквизиты с договором и актом установки или замены счётчика на дату начисления.")

    selected = rates.get((store, period), MISSING_NORM)
    norm = selected.row
    if norm is None:
        if trace is not None and selected.candidates:
            trace["norm_candidates"] = selected.candidates
        return result(6, QUERY, selected.reason, selected.action)
    if trace is not None:
        trace["norm"] = norm
    nq, nn = number(norm["norm_qty"]), number(norm["norm_net"])
    if not label(norm["version"]) or nq is None or nn is None or nq <= 0 or nn <= 0:
        issues = norm.get("measure_issues", {})
        reason = "; ".join(issues.values()) or "Некорректный норматив или версия"
        return question(6, norm, ("version", "norm_qty", "norm_net"), reason,
                        "Уточнить версию и положительные нормативы.")
    for source in (row, norm):
        if not energy(source["unit"]):
            return question(7, source, ("unit",), "Несовпадение или неизвестность единиц",
                            "Проверить единицы энергии в обеих выгрузках.")
    if net is None or net < 0 or qty < 0:
        reason = row.get("measure_issues", {}).get("net", "Некорректная сумма без НДС или потребление")
        return question(8, row, ("net",), reason, "Проверить исходные числовые поля.")

    dq, dn = exact_sum((qty, nq.copy_negate())), exact_sum((net, nn.copy_negate()))
    flagged = exceeds(qty, nq, thresholds[0]) or exceeds(net, nn, thresholds[1])
    values[4:11] = [nq, nn, label(norm["version"]), dq, dq / nq, dn, dn / nn]
    reason = (f"Энергия {plain(qty)} / {plain(nq)} кВт·ч, "
              f"сумма {plain(net)} / {plain(nn)} руб. без НДС. "
              f"Пороги {plain(thresholds[0])}% и {plain(thresholds[1])}%.")
    return result(8, OVER if flagged else NORMAL, reason)
