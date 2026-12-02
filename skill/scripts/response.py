"""Проверка фактов ответа и сборка сообщения сотруднику. Используется и на стенде."""
import argparse
from collections import Counter
from hashlib import sha256
import json
from pathlib import Path
import re
import secrets
import sys
import tempfile
from zipfile import BadZipFile


# Модель выбирает действие; формулировки согласованы с ролью сотрудника.
ACTIONS = {
    "deviations": (
        "Сопоставьте счёт с действующим нормативом.",
        "Сопоставьте счёт с нормативом.",
        "Сверьте период и объём в документах поставщика.",
        "Сверьте объём со счётом.",
        "Сверьте потребление и сумму без НДС с нормативом за месяц.",
    ),
    "exceptions": (
        "Сверьте исходную строку с первичным документом.",
        "Уточните причину у поставщика.",
        "Проверьте основание.",
        "Сверьте реквизиты.",
        "Проверьте первичный документ и уточните недостающие данные.",
    ),
}

DELIVERIES = {
    "local": "[Сверка.xlsx](Сверка.xlsx)",
    "card": "",
    "unavailable": "Книга рассчитана. Штатный инструмент выдачи файлов недоступен. Обратитесь к владельцу пространства.",
    "failed": "Книга рассчитана. Выдача файла не подтверждена. Повторите выдачу из этой задачи.",
}
UNVERIFIED_COPY = ("Книга рассчитана. Выданная копия не прошла проверку. "
                   "Не используйте файл из карточки этой задачи для согласования. Повторите выдачу из исходного шаблона.")


def native_target(root, previous=None):
    """Выбирает свободное имя в корне сессии. Создание файла выполняет только инструмент Excel."""
    if not root.is_dir():
        raise ValueError("Для выдачи требуется существующий корень файлов текущей сессии.")
    for _ in range(8):
        name = f"Сверка-{secrets.token_hex(16)}.xlsx"
        if name == previous:
            continue
        try:
            (root / name).lstat()
        except FileNotFoundError:
            return name
    raise ValueError("Не удалось выбрать свободное имя для выдачи книги.")


def facts(summary):
    counts = {key: summary[key] for key in ("rows", "normal", "exceeded", "exceptions", "questions")}
    reasons = summary["reasons"]
    top = sorted(reasons, key=lambda reason: (-reasons[reason], reason))[:3]
    return {"counts": counts, "documents": summary["documents"], "reasons": {key: reasons[key] for key in top}}


def check_counts(actual, expected):
    return (isinstance(actual, dict) and actual.keys() == expected.keys()
            and all(type(actual[k]) is int and actual[k] == v for k, v in expected.items()))


def chat_reply(raw, summary, *, delivery="local"):
    if not isinstance(raw, str) or not raw.strip():
        raise ValueError("API вернул пустой текст ответа.")
    text = raw.strip()
    if text.startswith("```") and text.endswith("```"):
        text = text.split("\n", 1)[-1].removesuffix("```").strip()
    result = json.loads(text)
    if not isinstance(result, dict):
        raise ValueError("Ожидается объект JSON.")
    expected = facts(summary)
    if set(result) == {"deviations", "exceptions"}:
        catalog = {
            "deviations": {"compare_plan": "Сопоставьте счёт с действующим нормативом.",
                           "compare_period": "Сверьте период и объём в документах поставщика."},
            "exceptions": {"verify_source": "Сверьте исходную строку с первичным документом.",
                           "verify_ids": "Сверьте реквизиты.", "ask_provider": "Уточните причину у поставщика."},
        }
        if any(not isinstance(result[k], str) or result[k] not in choices for k, choices in catalog.items()):
            raise ValueError("Ожидаются два кода разрешённых действий сотрудника.")
        result = dict(expected, advice={k: choices[result[k]] for k, choices in catalog.items()})
    if not check_counts(result.get("counts"), expected["counts"]):
        raise ValueError("Счётчики ответа расходятся с расчётом.")
    docs = result.get("documents")
    if (not isinstance(docs, list) or not all(isinstance(d, str) for d in docs)
            or Counter(docs) != Counter(expected["documents"])):
        raise ValueError("Номера или количество документов расходятся с расчётом.")
    if not check_counts(result.get("reasons"), expected["reasons"]):
        raise ValueError("Причины или их частоты расходятся с расчётом.")
    advice = result.get("advice")
    if not isinstance(advice, dict) or set(advice) != {"deviations", "exceptions"}:
        raise ValueError("Нужны отдельные рекомендации по двум листам.")
    if any(not isinstance(v, str) or not v.strip() or len(v) > 400 or ("<" in v and ">" in v)
           for v in advice.values()):
        raise ValueError("Нужна краткая рекомендация для каждого листа.")
    prose = " ".join(advice.values())
    for doc in sorted(set(expected["documents"]), key=len, reverse=True):
        # Упоминание известного документа допустимо целиком. Для числовых номеров
        # требуем маркер номера, чтобы не принять ошибочный счётчик за документ.
        marker = r"№\s*" if doc.isdecimal() else ""
        prose = re.sub(r"(?<![\w-])" + marker + re.escape(doc) + r"(?![\w-])", "", prose)
    if any(c.isdigit() for c in prose):
        raise ValueError("Совет содержит непроверенное число или номер документа.")
    # Заголовки подставляет интерфейс. Не выдаём сгенерированные адреса ячеек и названия колонок.
    if re.search(r"столбц|столбец|колонк|ячейк", prose, re.I):
        raise ValueError("Укажите действие по документам без ссылок на отдельные ячейки или колонки.")
    by_document = {f"Проверьте начисление по документу {doc}." for doc in expected["documents"]}
    for role, value in advice.items():
        if value.strip() not in ACTIONS[role] and not (role == "deviations" and value.strip() in by_document):
            raise ValueError("Выберите дословно подходящее действие из разрешённых для " + role + ".")
    return render(summary, expected, advice, delivery=delivery)


def factual_reply(summary, *, delivery="local"):
    """Возвращает только вывод сверки, если модель не смогла выбрать действия."""
    return render(summary, facts(summary), {"deviations": "", "exceptions": ""}, fallback=True, delivery=delivery)


def render(summary, expected, advice, fallback=False, delivery="local"):
    items = [f"{s} — {n}" for s,n in expected["reasons"].items()]
    hints = []
    if expected["counts"]["exceeded"]:
        hints.append(" ".join(filter(None, ["Отклонения.", summary.get("example_over"), advice["deviations"].strip()])))
    if expected["counts"]["exceptions"] or expected["counts"]["questions"]:
        cases = summary.get("examples_registry", [])
        hints.append(" ".join(filter(None, ["Реестр исключений.", *cases, advice["exceptions"].strip()])))
    alerts = summary.get("monthly_alerts", [])
    for group in sorted(alerts, key=lambda a: not a["over"])[:1]:
        hints.append(f"{group['store']}, {group['period']}. {group['note']}")
    status = "Сводка сформирована по расчёту. Рекомендации модели недоступны." if fallback else ""
    return "\n\n".join(filter(None, [summary["summary"], status, ", ".join(items), *hints,
                                    "Черновик уведомления. " + summary["notification"],
                                    DELIVERIES[delivery]]))


def check_native_template(path, summary):
    """Сверяет заголовки и число сохранённых строк до передачи шаблона штатному Excel."""
    from openpyxl import load_workbook
    from report import DETAIL, EXCEPTIONS, LOG

    layout = (("Отклонения", DETAIL, summary["rows"]),
              ("Реестр исключений", EXCEPTIONS, summary["exceptions"] + summary["questions"]),
              ("Журнал решений", LOG, summary["rows"]))
    workbook = load_workbook(path, read_only=True)
    try:
        if workbook.sheetnames != [title for title, _, _ in layout]:
            raise ValueError("Шаблон Excel не содержит ожидаемых трёх листов в нужном порядке.")
        for title, columns, count in layout:
            page = workbook[title]
            header = next(page.values, ())
            if list(header) != columns or page.max_row != count + 1:
                raise ValueError(f"В шаблоне Excel не совпали заголовки или число строк листа «{title}».")
    finally:
        workbook.close()


def native_excel_args(root, template, card_name):
    """Параметры проверенной штатной операции записи в пространстве GigaCowork."""
    return {"op": "write", "path": (root / card_name).as_posix(), "template": template.as_posix(),
            "sheet": "Отклонения", "anchor": "A1", "rows": [["ID магазина"]]}


def prepare_native(root, files, codes):
    """Готовит внутреннюю книгу и буквальный текст до вызова штатного Excel."""
    from native_check import template_digest
    from reconcile import run

    root = root.resolve()
    card_name = native_target(root)
    # Входы и результаты повторных запусков остаются в разных каталогах.
    target = Path(tempfile.mkdtemp(dir=root, prefix="audit-result-"))
    try:
        summary = run(files, target)
        raw = json.dumps(dict(zip(("deviations", "exceptions"), codes))) if codes else None
        body = chat_reply(raw, summary, delivery="card") if raw else factual_reply(summary, delivery="card")
        workbook = Path(summary["file"])
        check_native_template(workbook, summary)
        handoff = {
            "schema": 1, "attempt": 1, "card_name": card_name,
            "template": workbook.relative_to(root).as_posix(),
            "template_sha256": template_digest(workbook),
            "excel_args": native_excel_args(root, workbook, card_name),
            "handoff": (target / "Финал.json").relative_to(root).as_posix(),
            "body": body, "body_sha256": sha256(body.encode("utf-8")).hexdigest(),
        }
        save_native(target / "Финал.json", handoff)
    except Exception:
        # Удаляем только результаты этого незавершённого вызова.
        (target / "Сверка.xlsx").unlink(missing_ok=True)
        (target / "Финал.json").unlink(missing_ok=True)
        target.rmdir()
        raise
    return handoff


def save_native(path, handoff):
    data = json.dumps(handoff, ensure_ascii=False, indent=2).encode("utf-8")
    out = tempfile.NamedTemporaryFile(dir=path.parent, delete=False)
    temp = Path(out.name)
    try:
        with out:
            out.write(data)
        temp.replace(path)
    finally:
        temp.unlink(missing_ok=True)


def read_native(path, expected_sha256):
    """Проверяет внутреннюю запись текущего расчёта перед повтором или показом клиентом."""
    data = json.loads(path.read_bytes())
    if not isinstance(data, dict) or data.get("schema") != 1:
        raise ValueError("Неизвестный формат записи финального ответа.")
    if (not isinstance(data.get("body"), str) or expected_sha256 != data.get("body_sha256")
            or sha256(data["body"].encode("utf-8")).hexdigest() != expected_sha256):
        raise ValueError("Контрольная сумма текста отличается от результата расчёта.")
    if not re.fullmatch(r"Сверка-[0-9a-f]{32}\.xlsx", str(data.get("card_name", ""))):
        raise ValueError("Некорректное имя карточки в записи расчёта.")
    return data


class RetryNative(ValueError):
    """Первая выданная копия не прошла проверку. Публичный текст успеха пока не выдаётся."""


def present_native(path, handoff, card_name, card_file, *, unavailable=False):
    """Успех требует квитанции и фактических байтов текущей карточки в корне сессии."""
    from native_check import check_native_copy, template_digest

    failed = handoff["body"] + "\n\n" + DELIVERIES["failed"]
    unverified = handoff["body"] + "\n\n" + UNVERIFIED_COPY
    if unavailable:
        return handoff["body"] + "\n\n" + DELIVERIES["unavailable"]
    if card_name != handoff["card_name"] or card_file is None:
        return failed
    root = path.parent.parent
    template = path.parent / "Сверка.xlsx"
    try:
        if template_digest(template) != handoff["template_sha256"]:
            return unverified
    except OSError:
        return unverified
    try:
        expected = root / card_name
        if (expected.is_symlink() or card_file.is_symlink() or card_file.resolve(strict=True) != expected
                or not expected.is_file() or expected.samefile(template)):
            raise ValueError("Карточка не относится к новой книге в корне этой сессии.")
        check_native_copy(template, expected)
    except Exception as error:
        # Любая недоступная или нечитаемая книга остаётся невыданной.
        if handoff["attempt"] == 1:
            raise RetryNative(f"Копия не прошла проверку. Переиздайте из исходного шаблона: {error}") from error
        return unverified
    return handoff["body"]


def native_command():
    parser = argparse.ArgumentParser(description="Подготовка буквального ответа и параметров карточки Excel")
    operation = parser.add_mutually_exclusive_group(required=True)
    operation.add_argument("--prepare-native", metavar="КОРЕНЬ_СЕССИИ", type=Path)
    operation.add_argument("--retry-native", metavar="ФИНАЛ_JSON", type=Path)
    operation.add_argument("--present-native", metavar="ФИНАЛ_JSON", type=Path)
    parser.add_argument("files", metavar="XLSX", nargs="*", type=Path)
    choice = parser.add_mutually_exclusive_group()
    choice.add_argument("--select", nargs=2, metavar=("ОТКЛОНЕНИЯ", "РЕЕСТР"))
    choice.add_argument("--facts-only", action="store_true")
    receipt = parser.add_mutually_exclusive_group()
    receipt.add_argument("--card-name", help="Имя из подтверждённой отдельной карточки текущего вызова Excel")
    receipt.add_argument("--unavailable", action="store_true")
    parser.add_argument("--card-file", type=Path, help="Фактический путь созданной Excel книги в корне сессии")
    parser.add_argument("--body-sha256", help="Отпечаток из первой строки исходного успешного расчёта")
    args = parser.parse_args()
    if args.prepare_native:
        if (len(args.files) != 3 or not (args.select or args.facts_only)
                or args.card_name or args.card_file or args.unavailable or args.body_sha256):
            parser.error("Для подготовки передайте три книги и --select с двумя кодами либо --facts-only.")
        data = prepare_native(args.prepare_native, args.files, args.select)
    else:
        if args.files or args.select or args.facts_only:
            parser.error("Входные книги и выбор действий нужны только при подготовке.")
        path = (args.present_native or args.retry_native).resolve()
        if not args.body_sha256:
            parser.error("Нужен --body-sha256 из исходного расчёта.")
        data = read_native(path, args.body_sha256)
        if args.present_native:
            return present_native(path, data, args.card_name, args.card_file, unavailable=args.unavailable)
        if args.card_name or args.card_file or args.unavailable:
            parser.error("Подтверждение Excel нужно только при показе клиентом.")
        if data.get("attempt") != 1:
            raise ValueError("Повтор выдачи уже использован.")
        from native_check import template_digest
        root = path.parent.parent
        template = path.parent / "Сверка.xlsx"
        if template_digest(template) != data["template_sha256"]:
            raise ValueError("Внутренний шаблон изменён. Повтор выдачи по нему невозможен.")
        name = native_target(root, previous=data["card_name"])
        data.update(card_name=name, excel_args=native_excel_args(root, template, name), attempt=2)
        save_native(path, data)
    # Первая строка машинная, после одной пустой строки — готовый текст с исходными абзацами.
    header = {k: v for k, v in data.items() if k != "body"}
    return json.dumps(header, ensure_ascii=False) + "\n\n" + data["body"]


if __name__ == "__main__":
    if sys.argv[1:2] in (["--prepare-native"], ["--retry-native"], ["--present-native"]):
        from openpyxl.utils.exceptions import InvalidFileException

        try:
            sys.stdout.buffer.write(native_command().encode("utf-8"))
        except RetryNative as error:
            print(str(error), file=sys.stderr)
            sys.exit(3)
        except (OSError, ValueError, KeyError, BadZipFile, InvalidFileException) as error:
            sys.exit(f"Подготовка выдачи: {error}")
        sys.exit(0)
    if sys.argv[1:] == ["--actions"]:
        print(json.dumps(ACTIONS, ensure_ascii=False))
        sys.exit(0)
    if sys.argv[1:2] == ["--native-target"]:
        target_parser = argparse.ArgumentParser(description="Подобрать имя карточки Excel текущей сессии")
        target_parser.add_argument("--native-target", required=True, metavar="КОРЕНЬ_СЕССИИ", type=Path)
        try:
            print(native_target(target_parser.parse_args().native_target))
        except (OSError, ValueError) as error:
            sys.exit(f"Проверка имени вложения: {error}")
        sys.exit(0)
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("summary", type=Path, help="Сохранённый JSON расчёта")
    parser.add_argument("--delivery", choices=DELIVERIES, default="local",
                        help="local — локальная ссылка, card — отдельная карточка, unavailable/failed — ошибка выдачи")
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("draft", nargs="?", type=Path, help="Черновик ответа модели в JSON")
    mode.add_argument("--select", nargs=2, metavar=("ОТКЛОНЕНИЯ", "РЕЕСТР"),
                      help="Два выбранных кода действий. Черновик на диске не нужен.")
    mode.add_argument("--facts-only", action="store_true", help="Выдать готовые итоги при недоступности модели")
    args = parser.parse_args()
    try:
        summary = json.loads(args.summary.read_text(encoding="utf-8-sig"))
        if args.facts_only:
            print(factual_reply(summary, delivery=args.delivery))
        else:
            raw = (json.dumps(dict(zip(("deviations", "exceptions"), args.select)))
                   if args.select else args.draft.read_text(encoding="utf-8-sig"))
            print(chat_reply(raw, summary, delivery=args.delivery))
    except (OSError, ValueError, KeyError) as error:
        sys.exit(f"Проверка ответа: {error}")
