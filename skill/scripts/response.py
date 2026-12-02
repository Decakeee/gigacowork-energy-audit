"""Проверка фактов ответа и сборка сообщения сотруднику. Используется и на стенде."""
import argparse
from collections import Counter
import json
from pathlib import Path
import re
import secrets
import sys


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


def native_target(root):
    """Выбирает свободное имя в корне сессии. Создание файла выполняет только инструмент Excel."""
    if not root.is_dir():
        raise ValueError("Для выдачи требуется существующий корень файлов текущей сессии.")
    for _ in range(8):
        name = f"Сверка-{secrets.token_hex(16)}.xlsx"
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


if __name__ == "__main__":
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
