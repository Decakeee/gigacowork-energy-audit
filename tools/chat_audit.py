"""Независимая сверка видимого ответа с разметкой трёх листов эталона."""
from collections import Counter
import re


def expected_chat(sheets):
    counts = Counter(r[-2] for r in sheets["Отклонения"][1:])
    statuses = [sum(counts.values()), counts["В норме"], counts["Превышение"],
                sum(v for k, v in counts.items() if k.startswith("Исключение")), counts["Требуется уточнение"]]
    return list(zip(("Проверено строк", "В норме", "Превышений", "Исключений", "Требуют уточнения"), statuses))


def registry_categories(sheets):
    rows = sheets["Реестр исключений"][1:]
    groups = []
    titles = {"процентный формат вместо абсолютной величины": "Процентный формат",
              "пересчёт формулы не завершён": "Незавершённый пересчёт"}
    for row in rows:
        address, sep, issue = row[5].partition(": ")
        match = re.fullmatch(r"[A-Z]+\d+ \((.+)\)", address)
        groups.append(f"{titles[issue]} в колонке «{match[1]}»" if sep and match and issue in titles else None)
    frequencies = Counter(groups)
    for row, group in zip(rows, groups):
        status, reason = row[4:6]
        if status == "Исключение: дубль":
            reason = "Дубль документа"
        elif reason.startswith("Реквизиты:"):
            reason = "Расхождение или пропуск реквизитов"
        elif group and frequencies[group] > 1:
            reason = group
        yield reason


def reason_counts(sheets):
    return Counter(registry_categories(sheets))


def reply_errors(reply, sheets, strict_template=True, *, attachment_present=None):
    if not isinstance(reply, str) or not reply.strip():
        return ["В журнале отсутствует видимый ответ пользователю."]
    text = reply.replace("**", "").strip()
    errors = []
    aliases = [r"(?:проверено(?: строк)?|всего проверено)", r"(?:в норме|в пределах норматива)",
               r"(?:превышений|превышения норматива|с превышением норматива)",
               r"исключени[йя]", r"требуют уточнения"]
    for (name, value), pattern in zip(expected_chat(sheets), aliases):
        found = re.findall(r"(?<!\w)" + pattern + r"\s*[:|—–-]?\s*(\d+)\b(?![.,]\d)", text, re.I)
        if found != [str(value)]:
            errors.append(f"Проверить счётчик «{name}» в чате.")
    if strict_template:
        counts = reason_counts(sheets)
        for reason in sorted(counts, key=lambda why: (-counts[why], why))[:3]:
            found = re.findall(re.escape(reason) + r"\s*[—–:-]\s*(\d+)\b(?![.,]\d)", text, re.I)
            if found != [str(counts[reason])]:
                errors.append(f"Пропущена или неверна частота причины «{reason}».")
    title = re.search(r"\bчерновик уведомления(?: ответственному)?[.:\s]*", text, re.I)
    has_attachment = "сверка.xlsx" in text.casefold() if attachment_present is None else attachment_present
    if not title or not has_attachment:
        errors.append("Проверить наличие уведомления и файла в сохранённом ответе.")
    notification = text[title.end():] if title else ""
    docs = [str(r[1]) for r in sheets["Журнал решений"][1:] if r[-2] == "Превышение"]
    if docs:
        label = ", ".join(docs[:5]) + (f" и ещё {len(docs)-5}" if len(docs) > 5 else "")
        if not re.search(r"\bдокументам\s+" + re.escape(label) + r"\.(?:\s|$)", notification, re.I):
            errors.append("В уведомлении пропущен или добавлен документ с превышением.")
    elif "превышений по проверенным строкам нет" not in notification.casefold():
        errors.append("В уведомлении отсутствует подтверждение нулевого числа превышений.")
    registry = len(sheets["Реестр исключений"]) - 1
    reported = re.findall(r"в реестре\s+(\d+)\s+строк", notification, re.I)
    if (registry or reported) and reported != [str(registry)]:
        errors.append("Количество строк для ручной проверки расходится с реестром.")
    months = {(r[0], r[1]): r[-1] for r in sheets["Отклонения"][1:] if "Месяц: сверено" in str(r[-1])}
    conflicts = {(r[1], r[2]) for r in sheets["Реестр исключений"][1:]
                 if ". Различаются поля:" in r[5] and
                 (r[4] == "Исключение: дубль" or
                  (r[4] == "Требуется уточнение" and ". Совпадает ключ исходной строки " in r[5]))}
    ordered = list(dict.fromkeys((r[2], r[3]) for r in sheets["Журнал решений"][1:]
                                 if (r[2], r[3]) in conflicts))
    count_text = re.findall(r"Месяцев с конфликтующими копиями:\s*(\d+)\b(?![.,]\d)", text, re.I)
    if (conflicts or count_text) and count_text != [str(len(conflicts))]:
        errors.append("Количество месяцев с конфликтующими копиями расходится с реестром.")
    if ordered:
        names = [f"{store} ({period:%Y-%m})" for store, period in ordered[:3]]
        listing = ", ".join(names) + (f" и ещё {len(ordered)-3}" if len(ordered) > 3 else "")
        if ("месячный итог предварительный" not in notification.casefold() or
                not re.search(r"с первичным документом:\s*" + re.escape(listing) + r"\.(?:\s|$)", notification, re.I)):
            errors.append("В уведомлении пропущены предварительный характер итога или магазины с конфликтующими копиями.")
    over = sum("порог превышен." in reason for reason in months.values())
    partial = sum("Вне итога:" in reason for reason in months.values())
    signals = re.findall(
        r"Месячных превышений по сверенным документам:\s*(\d+);\s*групп с неполным составом:\s*(\d+)\.",
        notification, re.I)
    if (over or partial or conflicts or signals) and signals != [(str(over), str(partial))]:
        errors.append("Месячные предупреждения в чате расходятся с эталоном.")
    return errors
