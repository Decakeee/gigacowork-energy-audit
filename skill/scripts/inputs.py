"""Чтение трёх книг и нормализация значений, используемых в сверке."""
import re
import unicodedata
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from io import BytesIO
from math import isfinite

from openpyxl import load_workbook


def words(value):
    return " ".join(unicodedata.normalize("NFKC", label(value)).casefold().replace("ё", "е").split())


def identifier(value):
    # Между двумя числовыми частями граница значима: ТТ-01-02 и ТТ-0102 — разные ключи.
    parts = re.split(r"(?<=[0-9])[\W_]+(?=[0-9])", words(value))
    compact = ["".join(ch for ch in part if ch.isalnum()) for part in parts]
    return ":".join(re.sub(r"[0-9]+", lambda m: m[0].lstrip("0") or "0", part) for part in compact)


def label(value):
    return "" if value is None else str(value).strip()


def energy(value):
    return words(value).replace(" ", "") in {"квт·ч", "квт⋅ч", "квт*ч", "квтч", "квт•ч", "kwh"}


NUMERIC_TEXT = re.compile(
    r"[+-]?(?:(?:[0-9]{1,3}(?:[ \u00a0\u202f][0-9]{3})+|[0-9]+)(?:[.,][0-9]+)?|[.,][0-9]+)"
    r"(?:[eE][+-]?[0-9]+)?"
)
XLSX_MIN_POSITIVE = Decimal("2.2250738585072014E-308")
XLSX_MAX = Decimal("9.99999999999999E307")


def excel_range(value):
    """Проверяет диапазон числовой ячейки, не округляя значение в контексте Decimal."""
    return value.is_finite() and (not value or XLSX_MIN_POSITIVE <= value.copy_abs() <= XLSX_MAX)


def number(value):
    if isinstance(value, bool):
        return None
    raw = label(value)
    if not NUMERIC_TEXT.fullmatch(raw):
        return None
    try:
        result = Decimal(raw.replace("\xa0", "").replace("\u202f", "").replace(" ", "").replace(",", "."))
        if not excel_range(result):
            return None
        return result if result else Decimal(0)
    except InvalidOperation:
        return None


MONTH_NAMES = {
    name: i for i, forms in enumerate((
        "январь января янв", "февраль февраля фев", "март марта мар", "апрель апреля апр",
        "май мая", "июнь июня июн", "июль июля июл", "август августа авг",
        "сентябрь сентября сен сент", "октябрь октября окт", "ноябрь ноября ноя",
        "декабрь декабря дек",
    ), 1) for name in forms.split()
}


def day(value, month=False):
    if isinstance(value, datetime):
        value = value.date()
    if not isinstance(value, date):
        formats = ["%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y"]
        if month:
            written = re.fullmatch(r"([а-я]+)\.?\s+([0-9]{4})(?:\s+г(?:ода|\.)?)?", words(value))
            if written and written[1] in MONTH_NAMES and int(written[2]):
                return date(int(written[2]), MONTH_NAMES[written[1]], 1)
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
    "id": ["ID магазина", "ИД магазина", "ID ТТ", "Код магазина", "Код ТТ", "Код торговой точки"],
    "period": ["Период (месяц)", "Период", "Месяц", "Расчётный месяц", "Расчётный период"],
    "start": ["Начало периода", "Дата начала периода", "Дата нач."],
    "end": ["Конец периода", "Дата окончания периода", "Дата кон."],
    "doc": ["Номер документа", "№ документа", "Номер док."],
    "type": ["Тип начисления", "Тип начисления (основное, перерасчёт)"],
    "qty": ["Потребление", "Объем потребления", "Потребление, кВт·ч", "Объём потребления, кВт·ч"],
    "unit": ["Единица измерения", "Ед. изм.", "Ед. измерения"],
    "net": ["Сумма без НДС", "Сумма без НДС, руб.", "Начислено без НДС, руб.",
            "Начислено без НДС", "Сумма, руб. без НДС"],
    "norm_qty": ["Норматив потребления", "Норматив потребления (кВт·ч)", "Норматив, кВт·ч"],
    "norm_net": ["Норматив суммы (руб. без НДС)", "Норматив суммы", "Норматив суммы без НДС",
                 "Норматив, руб.", "Норматив суммы, руб."],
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
def _header_name(value):
    """Нормализует оформление, не удаляя смысловые слова, единицы и знак процента."""
    if not isinstance(value, str):
        return ""
    text = re.sub(r"\bквт\s*[·⋅*•]?\s*ч\b", "квтч", words(value))
    return " ".join(re.sub(r"[.,_()\[\]]+", " ", text).split())


HEADERS = {_header_name(alias): key for key, aliases in ALIASES.items() for alias in aliases}
HEADER_PREFIXES = {name[:position] for name in HEADERS for position, char in enumerate(name) if char == " "}
HEADER_QUALIFIERS = {"квт", "квтч", "руб", "рублей", "руб без ндс", "руб с ндс",
                     "без ндс", "с ндс", "ндс", "включая ндс", "%"}


CODE_FIELDS = {"id", "account", "meter", "doc", "version"}
MASK_TOKEN = re.compile(r'0|"[^"]*"|\\.|[- /]')


def _numeric_code(value, fmt):
    """Восстанавливает отображение целочисленного кода только для однозначных масок Excel."""
    if (isinstance(value, float) and not isfinite(value)) or value < 0 or int(value) != value:
        raise ValueError("номер должен быть текстом или неотрицательным целым числом")
    digits = str(int(value))
    if len(digits) > 15:
        raise ValueError("числовой номер длиннее 15 цифр; нужен исходный текст")
    if fmt in ("General", "@", "0"):
        return digits
    tokens = MASK_TOKEN.findall(fmt)
    slots = tokens.count("0")
    if not slots or "".join(tokens) != fmt:
        raise ValueError(f"неоднозначный числовой формат номера «{fmt}»; нужен текст")
    padded = digits.zfill(slots)
    groups = iter([padded[:len(padded) - slots + 1], *padded[len(padded) - slots + 1:]])
    return "".join(next(groups) if t == "0" else t[1:-1] if t.startswith('"')
                   else t[1:] if t.startswith("\\") else t for t in tokens)


def _field_value(key, cell):
    """Извлекает значение ячейки. Ошибка Excel не может стать номером счёта или документа."""
    value = cell.value
    if cell.data_type == "e":
        raise ValueError(f"ошибка Excel {value}")
    if value is None:
        return None
    if key in CODE_FIELDS:
        if isinstance(value, bool):
            raise ValueError("логическое значение вместо идентификатора")
        if isinstance(value, (int, float)):
            return _numeric_code(value, cell.number_format)
        if not isinstance(value, str):
            raise ValueError("неоднозначный тип идентификатора; нужен текст")
    return value


def _schema(keys):
    roles = [role for role, required in REQUIRED.items() if required.issubset(keys)]
    # Дополнительное «Название» может быть и в финансовой выгрузке с пропущенным полем.
    financial = [role for role in ("charges", "norms")
                 if len((REQUIRED[role] - {"id", "period", "unit"}).intersection(keys)) >= 2]
    near_financial_schema = any(len(REQUIRED[r].difference(keys)) <= 1 for r in financial)
    if near_financial_schema and "stores" in roles:
        roles.remove("stores")
    return keys, roles, financial


def _table_rows(sheet, start=1):
    """Возвращает физические строки. У составной шапки номер относится к нижней строке."""
    iterator = iter(enumerate(sheet.iter_rows(min_row=start), start))
    current = next(iterator, None)
    while current is not None:
        line, row = current
        following = next(iterator, None)
        upper = [_header_name(cell.value) for cell in row]
        keys = [HEADERS.get(text) for text in upper]
        if following and (any(keys) or any(text in HEADER_PREFIXES for text in upper)):
            next_line, next_row = following
            lower = [_header_name(cell.value) for cell in next_row]
            combined = []
            joined = False
            for col in range(max(len(row), len(next_row))):
                top = upper[col] if col < len(row) else ""
                bottom = lower[col] if col < len(next_row) else ""
                # Не переносим общий заголовок вправо в соседние колонки по догадке.
                name = " ".join(filter(None, (top, bottom)))
                key = HEADERS.get(name)
                combined.append(key)
                joined |= bool(top and bottom and key)
            qualifier_row = bool(set(lower) - {""}) and all(not name or name in HEADER_QUALIFIERS for name in lower)
            if (joined or qualifier_row) and all(c.value is None or (isinstance(c.value, str) and c.data_type == "s") for c in next_row):
                schema = _schema(combined)
                if schema[1] or qualifier_row:
                    yield next_line, next_row, schema
                    current = next(iterator, None)
                    continue
        yield line, row, _schema(keys)
        current = following


def _columns(role, keys, location):
    needed = REQUIRED[role] | ({"account", "meter"}.intersection(keys) if role in {"charges", "stores"} else set())
    columns = {}
    for key in sorted(needed):
        if keys.count(key) != 1:
            raise ValueError(f"{location}: повторяется заголовок «{ALIASES[key][0]}».")
        columns[key] = keys.index(key)
    return columns


def _read_cached_formulas(path, title, pending, content):
    """Читает сохранённые результаты формул только при их наличии в значимых полях."""
    cached = load_workbook(path if content is None else BytesIO(content),
                           read_only=True, data_only=True, keep_links=False)
    try:
        page = cached[title]
        page.reset_dimensions()
        start, end = min(pending), max(pending)
        for line, row in enumerate(page.iter_rows(min_row=start, max_row=end), start):
            for record, key, col, coordinate in pending.get(line, ()):
                try:
                    if col >= len(row) or row[col].value is None:
                        raise ValueError("у формулы нет сохранённого результата; пересчитайте исходную книгу")
                    record[key] = _field_value(key, row[col])
                    record.setdefault("cached_cells", []).append(coordinate)
                except ValueError as exc:
                    record.setdefault("cell_issues", []).append(f"{coordinate} ({ALIASES[key][0]}): {exc}")
    finally:
        cached.close()


def read_input(path, content=None):
    """Может читать точные байты, для которых вызывающий код уже сохранил контрольную сумму."""
    book = load_workbook(path if content is None else BytesIO(content),
                         read_only=True, data_only=False, keep_links=False)
    found = []
    best_hint = None
    try:
        for sheet in book:
            # Некоторые выгрузки указывают A1:A1 даже при наличии тысяч строк.
            # Доверяем физическим строкам, а не сохранённым метаданным размера листа.
            sheet.reset_dimensions()
            for position, _, (keys, matches, financial) in _table_rows(sheet):
                for role in financial or REQUIRED:
                    required = REQUIRED[role]
                    present = required.intersection(keys)
                    rank = len(present) / len(required), len(present)
                    if len(present) >= 2 and (best_hint is None or rank > best_hint[0]):
                        best_hint = rank, role, sorted(required - present)
                if matches:
                    found.extend((sheet.title, position, role, keys) for role in matches)
                    break
        if len(found) != 1:
            detail = ""
            if found:
                detail = " Источники: " + ", ".join(f"«{name}», строка {line} ({ROLES[role]})" for name, line, role, _ in found) + "."
            elif best_hint:
                _, role, missing = best_hint
                detail = f" Для роли «{ROLES[role]}» нужны поля: " + ", ".join(ALIASES[k][0] for k in missing) + "."
            raise ValueError(f"{path.name}: найдено таблиц с подходящей схемой: {len(found)}." + detail)
        sheet, header, role, keys = found[0]
        columns = _columns(role, keys, f"{path.name}, {sheet}, строка {header}")
        records, pending = [], {}
        for line, row, (other_keys, other_roles, _) in _table_rows(book[sheet], header + 1):
            # При повторе шапки на новой печатной странице сохраняем физический номер строки.
            if other_roles:
                if other_roles != [role]:
                    raise ValueError(f"{path.name}, {sheet}, строка {line}: в одном листе найдены таблицы разных ролей.")
                columns = _columns(role, other_keys, f"{path.name}, {sheet}, строка {line}")
                continue
            if not any(i < len(row) and row[i].value is not None and label(row[i].value) for i in columns.values()):
                continue
            record = {"line": line, "file": path.name, "sheet": sheet}
            for key, col in columns.items():
                cell = row[col] if col < len(row) else None
                if cell is not None and cell.data_type == "f":
                    record[key] = None
                    pending.setdefault(line, []).append((record, key, col, cell.coordinate))
                    continue
                try:
                    record[key] = _field_value(key, cell) if cell is not None else None
                except ValueError as exc:
                    record[key] = None
                    record.setdefault("cell_issues", []).append(f"{cell.coordinate} ({ALIASES[key][0]}): {exc}")
            records.append(record)
        if pending:
            _read_cached_formulas(path, sheet, pending, content)
        return role, records
    finally:
        book.close()
