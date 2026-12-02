"""Независимый эталон текста. Использует только три размеченных листа и шесть пар действий."""
from os.path import commonprefix

from chat_audit import expected_chat, reason_counts


DEVIATIONS = {
    "compare_plan": "Сопоставьте счёт с действующим нормативом.",
    "compare_period": "Сверьте период и объём в документах поставщика.",
}
EXCEPTIONS = {
    "verify_source": "Сверьте исходную строку с первичным документом.",
    "verify_ids": "Сверьте реквизиты.",
    "ask_provider": "Уточните причину у поставщика.",
}
LOCAL_LINK = "[Сверка.xlsx](Сверка.xlsx)"


def expected_bodies(sheets, delivery, *, fallback=False):
    """Восстанавливает все разрешённые ответы независимо от JSON, скриптов и журнала агента."""
    if delivery not in ("card", "local"):
        raise ValueError("Для успешной проверки требуется штатная карточка либо локальная выдача.")
    ledger = sheets["Журнал решений"][1:]
    registry = sheets["Реестр исключений"][1:]
    counters = expected_chat(sheets)
    summary = " ".join(f"{label}: {count}." for label, count in counters)
    reasons = reason_counts(sheets)
    top = sorted(reasons, key=lambda why: (-reasons[why], why))[:3]
    reason_line = ", ".join(f"{reason} — {reasons[reason]}" for reason in top)
    docs = [str(row[1]) for row in ledger if row[-2] == "Превышение"]
    first_over = next((f"Отклонения. Документ {r[1]}. {r[-1].split(' Месяц:', 1)[0]}"
                       for r in ledger if r[-2] == "Превышение"), "")
    sample = ""
    for line, _, _, doc, status, reason, action in registry:
        category = ("Дубль документа" if status == "Исключение: дубль" else
                    "Расхождение или пропуск реквизитов" if reason.startswith("Реквизиты:") else reason)
        if category == top[0]:
            where = f"Документ {doc}" if doc is not None else f"Исходная строка {line}"
            sample = f"Реестр исключений. {where} — {reason}. {action}"
            break
    note = "Превышений по проверенным строкам нет."
    if docs:
        note = "Проверьте начисления по документам " + ", ".join(docs[:5])
        note += (f" и ещё {len(docs)-5}" if len(docs) > 5 else "") + "."
    if registry:
        note += f" В реестре {len(registry)} строк для ручной проверки."

    # Группы следуют первому появлению в источнике. Сам месячный расчёт уже размечен в эталоне.
    order = dict.fromkeys((row[2], row[3]) for row in ledger)
    notes = {}
    for _, _, store, period, _, _, reason in ledger:
        if " Месяц: сверено " in reason:
            notes[store, period] = reason[reason.index(" Месяц: сверено ") + 1:]
    over = [key for key in order if "порог превышен." in notes.get(key, "")]
    partial = [key for key in order if "Вне итога:" in notes.get(key, "")]
    unconfirmed = [key for key in order if "Месячный итог предварительный." in notes.get(key, "")]
    alerted = [key for key in order if key in over or key in partial or key in unconfirmed]
    month = ""
    if alerted:
        first = (over or alerted)[0]
        month = f"{first[0]}, {first[1]:%Y-%m}. {notes[first]}"
        note += (f" Месячных превышений по сверенным документам: {len(over)}; "
                 f"групп с неполным составом: {len(partial)}.")
        if over:
            note += " Проверьте месячный итог: " + ", ".join(f"{s} ({p:%Y-%m})" for s, p in over[:3]) + "."
    if unconfirmed:
        summary += f" Месяцев с конфликтующими копиями: {len(unconfirmed)}."
        note += (" Месячный итог предварительный. Сопоставьте расходящиеся копии с первичным документом: "
                 + ", ".join(f"{s} ({p:%Y-%m})" for s, p in unconfirmed[:3])
                 + (f" и ещё {len(unconfirmed)-3}" if len(unconfirmed) > 3 else "") + ".")

    variants = {}
    pairs = [("facts_only", "", "")] if fallback else [
        (f"{d}/{e}", action, review) for d, action in DEVIATIONS.items() for e, review in EXCEPTIONS.items()]
    for name, action, review in pairs:
        lines = [summary, "Сводка сформирована по расчёту. Рекомендации модели недоступны." if fallback else "",
                 reason_line, " ".join(filter(None, (first_over, action))) if first_over else "",
                 " ".join(filter(None, (sample, review))) if sample else "", month, f"Черновик уведомления. {note}"]
        if delivery == "local":
            lines.append(LOCAL_LINK)
        variants[name] = "\n\n".join(filter(None, lines))
    return variants


def exact_body(reply, sheets, delivery, *, fallback=False):
    """Сравнивает все символы, включая границы абзацев. Не исправляет пробелы, буквы и пунктуацию."""
    if not isinstance(reply, str):
        raise ValueError("Тело ответа должно быть строкой.")
    variants = expected_bodies(sheets, delivery, fallback=fallback)
    for name, body in variants.items():
        if reply == body:
            return {"passed": True, "variants": len(set(variants.values())), "matched_variant": name,
                    "closest_variant": name, "first_difference": None}
    actual = reply.split("\n\n")

    def agreement(pair):
        paragraphs = pair[1].split("\n\n")
        # Подбираем вариант для объяснения, на вердикт влияет только точное равенство выше.
        return (sum(a == b for a, b in zip(actual, paragraphs)),
                sum(len(commonprefix([a, b])) for a, b in zip(actual, paragraphs)))

    closest, expected = max(variants.items(), key=agreement)
    index = len(commonprefix([reply, expected]))
    return {"passed": False, "variants": len(set(variants.values())), "matched_variant": None,
            "closest_variant": closest, "first_difference": {
                "character": index + 1, "paragraph": expected[:index].count("\n\n") + 1,
                "expected": expected[index:index + 24], "observed": reply[index:index + 24]}}


if __name__ == "__main__":
    import argparse
    import hashlib
    import json
    from pathlib import Path

    from verify import ROOT, content

    parser = argparse.ArgumentParser(description="Сравнить тела ранее записанных сообщений с целыми разрешёнными вариантами.")
    parser.add_argument("--archive-v15", required=True, type=Path, help="Сохранённый evidence/gigacowork/replies.json из тега v1.5.0")
    parser.add_argument("--out", type=Path)
    args = parser.parse_args()
    raw = args.archive_v15.read_bytes()
    archive_sha = hashlib.sha256(raw).hexdigest()
    if archive_sha != "4f84b9527cd3789b073eff1fdb5b7839c5e35ef663658e8e9edd1b64044bb349":
        parser.error("Байты исходного файла replies.json из тега v1.5.0 изменены.")
    data = json.loads(raw)
    if data["agent_zip_sha256"] != "ed7e4a51e9d7e4960d5125352e3bf5dd53bac0b05a40bc883d8b4f72cf056c20":
        parser.error("Нужен исходный протокол тега v1.5.0.")
    folders = {"base": "", "stores": "Магазины", "monthly": "Месяц", "winter": "Зима"}
    refs = {group: content(ROOT / "fixtures" / folder / "Эталон.xlsx") for group, folder in folders.items()}
    records = []
    for row in data["runs"]:
        text = row["reply"]
        if hashlib.sha256(text.encode()).hexdigest() != row["reply_sha256"]:
            parser.error("Отпечаток архивного ответа не совпал.")
        bare = text.removesuffix("\n\nСверка.xlsx")
        records.append({"dataset": row["dataset"], "run": row["run"], "reply_sha256": row["reply_sha256"],
                        "as_recorded": exact_body(text, refs[row["dataset"]], "card")["passed"],
                        "with_legacy_filename_allowed": exact_body(bare, refs[row["dataset"]], "card")["passed"]})
    result = {"source_tag": "v1.5.0", "archive_sha256": archive_sha,
              "new_model_calls": 0, "total": len(records), "as_recorded": sum(r["as_recorded"] for r in records),
              "with_legacy_filename_allowed": sum(r["with_legacy_filename_allowed"] for r in records), "runs": records}
    print(json.dumps({k:v for k,v in result.items() if k != "runs"}, ensure_ascii=False))
    if args.out:
        args.out.write_bytes((json.dumps(result, indent=2, ensure_ascii=False)+"\n").encode())
