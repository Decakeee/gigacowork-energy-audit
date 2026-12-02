"""Сравнивает реальный текст чата с данными скачанной книги и сохраняет отдельный вариант по запросу."""
import argparse
import json
from pathlib import Path
import sys
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException

from exact_reply import exact_body, expected_bodies
from verify import content, trace_errors


HEADERS = {
    "Отклонения": ("ID магазина", "Период", "Потребление, кВт·ч", "Начислено без НДС, руб.",
                  "Норматив, кВт·ч", "Норматив, руб.", "Версия норматива", "Отклонение, кВт·ч",
                  "Отклонение, % (кВт·ч)", "Отклонение, руб.", "Отклонение, % (руб.)", "Статус", "Обоснование"),
    "Реестр исключений": ("Строка источника", "ID магазина", "Период", "Номер документа", "Статус", "Причина", "Действие"),
    "Журнал решений": ("Строка источника", "Номер документа", "ID магазина", "Период", "Правило", "Статус", "Основание"),
}


def check(workbook, reply_file, destination=None, *, normalize_crlf=False):
    sheets = content(workbook)
    if (list(sheets) != list(HEADERS) or
            any(not rows or tuple(rows[0]) != HEADERS[name] for name, rows in sheets.items())):
        raise ValueError("Требуются три листа выходной книги с предусмотренными заголовками в исходном порядке.")
    if len(sheets["Отклонения"]) < 2 or len(sheets["Отклонения"]) != len(sheets["Журнал решений"]):
        raise ValueError("В книге должны присутствовать начисления и столько же строк в журнале.")
    issues = trace_errors(sheets)
    if issues:
        raise ValueError(issues[0])
    # Читаем байты напрямую. Удаляется только сигнатура UTF-8, символы CR, LF и пробелы сохраняются.
    reply = reply_file.read_bytes().decode("utf-8-sig")
    answer = exact_body(reply, sheets, "card")
    if normalize_crlf:
        # Это дополнительная диагностика копии из Блокнота. Исходный вердикт и код возврата не меняются.
        windows = exact_body(reply.replace("\r\n", "\n"), sheets, "card")
        answer["windows_newlines"] = {"crlf_pairs": reply.count("\r\n"), **windows}
    if destination:
        closest = answer.get("windows_newlines", answer)["closest_variant"]
        body = expected_bodies(sheets, "card")[closest]
        # Исключительное создание также защищает исходную книгу, текст и ранее записанный шаблон.
        with destination.open("xb") as stream:
            stream.write(body.encode("utf-8"))
    return answer


def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--workbook", required=True, type=Path, help="Скачанная книга Excel с тремя листами")
    p.add_argument("--reply", required=True, type=Path, help="UTF-8 файл с точными абзацами ответа, без отдельной карточки")
    p.add_argument("--save-template", type=Path, help="Создать новый UTF-8 файл с ближайшим допустимым текстом")
    p.add_argument("--normalize-crlf", action="store_true", help="Отдельно показать результат замены CRLF на LF для текста "
                   "из Блокнота Windows. Основной вердикт, код возврата и лишний финальный перевод строки сохраняются.")
    args = p.parse_args(argv)
    try:
        result = check(args.workbook, args.reply, args.save_template, normalize_crlf=args.normalize_crlf)
    except (OSError, ValueError, TypeError, KeyError, AttributeError, IndexError, BadZipFile, InvalidFileException, ParseError) as exc:
        print(f"Ошибка проверки: {exc}", file=sys.stderr)
        return 2
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())
