"""Чтение трёх книг и нормализация значений, используемых в сверке."""
import re
import unicodedata
from datetime import date, datetime
from decimal import Decimal, InvalidOperation

from openpyxl import load_workbook


def words(value):
    return " ".join(unicodedata.normalize("NFKC", str(value or "")).casefold().replace("ё", "е").split())


def identifier(value):
    compact = "".join(ch for ch in words(value) if ch.isalnum())
    return re.sub(r"[0-9]+", lambda m: m[0].lstrip("0") or "0", compact)


def label(value):
    return "" if value is None else str(value).strip()


def energy(value):
    return words(value).replace(" ", "") in {"квт·ч", "квт⋅ч", "квт*ч", "квтч", "квт•ч", "kwh"}


NUMERIC_TEXT = re.compile(
    r"[+-]?(?:(?:[0-9]{1,3}(?:[ \u00a0\u202f][0-9]{3})+|[0-9]+)(?:[.,][0-9]+)?|[.,][0-9]+)"
    r"(?:[eE][+-]?[0-9]+)?"
)


def number(value):
    if isinstance(value, bool):
        return None
    raw = label(value)
    if not NUMERIC_TEXT.fullmatch(raw):
        return None
    try:
        result = Decimal(raw.replace("\xa0", "").replace("\u202f", "").replace(" ", "").replace(",", "."))
        return result if result.is_finite() else None
    except InvalidOperation:
        return None


def day(value, month=False):
    if isinstance(value, datetime):
        value = value.date()
    if not isinstance(value, date):
        formats = ["%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y"]
        if month:
            formats += ["%Y-%m", "%m.%Y", "%m/%Y"]
        for fmt in formats:
            try:
                value = datetime.strptime(label(value), fmt).date()
                break
            except ValueError:
                continue
        else:
            return None
    return value.replace(day=1) if month else value


# Роль определяют смысловые заголовки. Остальные колонки допустимы в любом порядке.
ALIASES = {
    "id": ["ID магазина", "ИД магазина", "ID ТТ", "Код магазина"],
    "period": ["Период (месяц)", "Период", "Месяц"],
    "start": ["Начало периода", "Дата начала периода"],
    "end": ["Конец периода", "Дата окончания периода"],
    "doc": ["Номер документа", "№ документа"],
    "type": ["Тип начисления", "Тип начисления (основное, перерасчёт)"],
    "qty": ["Потребление", "Объем потребления", "Потребление, кВт·ч"],
    "unit": ["Единица измерения", "Ед. изм.", "Ед. измерения"],
    "net": ["Сумма без НДС", "Сумма без НДС, руб.", "Начислено без НДС, руб."],
    "norm_qty": ["Норматив потребления", "Норматив потребления (кВт·ч)", "Норматив, кВт·ч"],
    "norm_net": ["Норматив суммы (руб. без НДС)", "Норматив суммы", "Норматив суммы без НДС", "Норматив, руб."],
    "version": ["Версия", "Версия норматива"],
    "since": ["Действует с", "Дата начала действия"],
    "name": ["Название", "Название магазина", "Наименование магазина"],
    "account": ["Лицевой счёт", "Номер лицевого счёта", "Л/с"],
    "meter": ["Счётчик", "Номер счётчика", "Заводской номер счётчика"],
}
REQUIRED = {
    "charges": {"id", "period", "start", "end", "doc", "type", "qty", "unit", "net"},
    "norms": {"id", "period", "norm_qty", "unit", "norm_net", "version", "since"},
    "stores": {"id", "name"},
}
ROLES = {"charges": "начисления", "norms": "нормативы", "stores": "справочник магазинов"}
HEADERS = {words(alias): key for key, aliases in ALIASES.items() for alias in aliases}


def read_input(path):
    book = load_workbook(path, read_only=True, data_only=True)
    found = []
    hints = []
    try:
        for sheet in book:
            rows = iter(sheet.values)
            for position, row in enumerate(rows, 1):
                if position > 30:
                    break
                keys = [HEADERS.get(words(cell)) for cell in row]
                matches = {r for r, required in REQUIRED.items() if required.issubset(keys)}
                # В финансовой выгрузке тоже может быть дополнительная колонка «Название».
                if matches.intersection({"charges", "norms"}):
                    matches.discard("stores")
                for role, required in REQUIRED.items():
                    present = required.intersection(keys)
                    if len(present) >= 2:
                        hints.append((len(present) / len(required), role, sorted(required - present)))
                    if role not in matches:
                        continue
                    if any(keys.count(k) != 1 for k in required):
                        raise ValueError(f"{path.name}, {sheet.title}: повторяется обязательный заголовок.")
                    found.append((sheet.title, position, role, keys))
                if found and found[-1][0] == sheet.title:
                    break
        if len(found) != 1:
            detail = ""
            if not found and hints:
                _, role, missing = max(hints, key=lambda x: x[0])
                detail = f" Для роли «{ROLES[role]}» нужны поля: " + ", ".join(ALIASES[k][0] for k in missing) + "."
            raise ValueError(f"{path.name}: найдено таблиц с подходящей схемой: {len(found)}." + detail)
        sheet, header, role, keys = found[0]
        columns = {key: keys.index(key) for key in REQUIRED[role]}
        if role in {"charges", "stores"}:
            for key in ("account", "meter"):
                if keys.count(key) > 1:
                    raise ValueError(f"{path.name}: повторяется заголовок «{ALIASES[key][0]}».")
                if key in keys:
                    columns[key] = keys.index(key)
        records = []
        for line, row in enumerate(book[sheet].iter_rows(min_row=header + 1, values_only=True), header + 1):
            if any(cell is not None and cell != "" for cell in row):
                record = {key: row[col] if col < len(row) else None for key, col in columns.items()}
                record["line"] = line
                records.append(record)
        return role, records
    finally:
        book.close()
