"""Сравнение выдаваемой копии с внутренним результатом до отправки карточки в чат."""
from contextlib import ExitStack
from copy import copy
from hashlib import sha256

from openpyxl import load_workbook

from provenance import retrieve


def template_digest(path):
    digest = sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def _view(page):
    return (page.sheet_state, page.freeze_panes, page.auto_filter.ref,
            set(map(str, page.merged_cells.ranges)),
            {key for key, row in page.row_dimensions.items() if row.hidden},
            {(col.min, col.max) for col in page.column_dimensions.values() if col.hidden})


def _annotation(cell):
    note, link = cell.comment, cell.hyperlink
    return ((note.text, note.author) if note is not None else None,
            (link.target, link.location, link.display, link.tooltip) if link is not None else None)


def _style(cell):
    # Идентификаторы стилей локальны для книги. Сопоставляем их содержимое.
    return (cell.number_format, copy(cell.font), copy(cell.fill), copy(cell.border),
            copy(cell.alignment), copy(cell.protection), cell.quotePrefix)


def check_native_copy(template, published):
    """По первому различию отклоняет файл. Байты ZIP после штатной пересборки могут отличаться."""
    with ExitStack() as stack:
        expected = load_workbook(template, data_only=False)
        stack.callback(expected.close)
        actual = load_workbook(published, data_only=False)
        stack.callback(actual.close)
        if actual.sheetnames != expected.sheetnames or actual.epoch != expected.epoch:
            raise ValueError("Различаются листы, их порядок или календарь книги.")
        if retrieve(actual) != retrieve(expected):
            raise ValueError("Различается паспорт исходных файлов и расчётного ядра.")
        styles = set()
        for reference in expected:
            shown = actual[reference.title]
            if (shown.max_row, shown.max_column, _view(shown)) != (
                    reference.max_row, reference.max_column, _view(reference)):
                raise ValueError(f"Изменилась структура листа «{reference.title}».")
            for left, right in zip(reference.iter_rows(), shown.iter_rows()):
                for src, dst in zip(left, right):
                    where = f"{reference.title}!{src.coordinate}"
                    if (src.data_type, src.value) != (dst.data_type, dst.value):
                        raise ValueError(f"{where}: изменено значение, тип ячейки или формула.")
                    if _annotation(src) != _annotation(dst):
                        raise ValueError(f"{where}: различаются примечания или гиперссылки.")
                    pair = (src.style_id, dst.style_id)
                    if pair not in styles:
                        if _style(src) != _style(dst):
                            raise ValueError(f"{where}: различаются форматы или оформление.")
                        styles.add(pair)
