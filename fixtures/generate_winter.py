"""Строит зимние входы и переносит заранее зафиксированную построчную разметку в Excel."""
import argparse
import csv
from datetime import date
from decimal import Decimal
from pathlib import Path

from generate import CHARGES, DETAIL, LOG, NORMS, REG, STORES, workbook

HERE = Path(__file__).resolve().parent
LABELS = HERE / "Зима/Разметка.tsv"
DEC, JAN = date(2025, 12, 1), date(2026, 1, 1)

# Строки выгрузки поставщика. Решения по ним хранятся отдельно в Разметка.tsv.
INVOICES = [
    (1, DEC, "СК-41", 1100, 5500, "вариант ID"),
    (1, JAN, "СК-41", 900, 4000, ""),
    (2, DEC, "Д-02", 1100.01, 5000, ""),
    (2, JAN, "Я-02", 800, 4400.01, ""),
    (3, DEC, "Д-03", 900, 5505, ""),
    (3, JAN, "Я-03", 1000, 4600, "kWh"),
    (4, DEC, "Д-04", 1200, 4800, ""),
    (4, JAN, "Я-04", 880, 4400, ""),
    (5, DEC, "Д-05", 1101, 5501, ""),
    (5, JAN, "Я-05", 0, 0, ""),
    (6, DEC, "Д-06", 600, 3000, ""),
    (6, DEC, "Д-06/2", 550, 2600, ""),
    (6, DEC, "Д-06", 600, 3000, ""),
    (6, JAN, "Я-06", 500, 2100, ""),
    (6, JAN, "Я-06/Р", -70, -350, "перерасчёт"),
    (7, DEC, "Д-07", 400, 2000, "часть"),
    (7, JAN, "Я-07", 850, 4000, ""),
    (8, DEC, "Д-08", 900, 4500, ""),
    (8, JAN, "Я-08", 810, 4050, ""),
    (9, DEC, "Д-09", 1200, 5000, ""),
    (9, JAN, "Я-09", 810, 4050, "кВт"),
    (10, DEC, "Д-10", 1150, 6000, ""),
    (10, JAN, "Я-10", 100, None, "известна сумма с НДС"),
    (99, DEC, "И-99", 1000, 5000, ""),
    (None, DEC, "БЕЗ-ИД", 700, 3500, ""),
    (7, DEC, "БЕЗ-МЕС", 700, 3500, "нет периода"),
    (10, JAN, "БЕЗ-КВТ", None, 4100, ""),
    (9, JAN, "Я-09", 810, 4050, "кВт"),
]


def input_tables():
    stores = [[f"СЕВ-{i:02}", f"Северный магазин {i}", f"00{i:03}70", f"СЧ-{i:03}",
               210 + 5*i, "08–21", "работает"] for i in range(1, 11)]
    rates = []

    def rate(i, period, qty, net, version, since):
        rates.append([f"сев_{i:03}", period, qty, "кВт·ч", net, version, since, "Зимний план"])

    for i in range(1, 11):
        rate(i, DEC, 1000, 5000, "Д-1", DEC)
        if i != 7:
            rate(i, JAN, 800 if i != 1 else 1200, 4000 if i != 1 else 6000, "Я-1", DEC)
    rate(1, JAN, 800, 4000, "Я-2", JAN)
    rate(1, JAN, 1500, 7500, "Я-3", date(2026, 1, 2))
    rate(2, DEC, 750, 3750, "Черновик-А", date(2025, 11, 20))
    rate(2, DEC, 1500, 7500, "Черновик-Б", date(2025, 11, 20))
    rate(8, DEC, 1300, 6500, "Д-?", None)
    rate(9, DEC, 1100, 5500, "Д-2", DEC)

    bills = []
    for i, month, doc, qty, net, variant in INVOICES:
        store = (f"СЕВ-{i:02}" if i else None)
        if variant == "вариант ID":
            store = " сЕв.0001 "
        account = f"00{i:03}70" if i else None
        meter = f"СЧ-{i:03}" if i else None
        start = month.replace(day=17) if variant in ("перерасчёт", "часть") else month
        unit = variant if variant in ("кВт", "kWh") else "кВт·ч"
        vat = round(net * .2, 2) if net is not None else None
        gross = round(net + vat, 2) if net is not None else 600
        bills.append([store, account, meter, None if variant == "нет периода" else month, start,
                      month.replace(day=31), doc, "перерасчёт" if variant == "перерасчёт" else "основное",
                      qty, unit, round(net / qty, 6) if qty and net is not None else None, net, vat, gross])
    return bills, rates, stores


QUERY = "Требуется уточнение"
TRAPS = {
    "Дубль строки 12": ("Исключение: дубль", "Дубль исходной строки 12", "Проверить повтор документа."),
    "Дубль строки 22": ("Исключение: дубль", "Дубль исходной строки 22", "Проверить повтор документа."),
    "Перерасчёт": ("Исключение: перерасчёт", "Корректировка ранее начисленного периода", "Сверить с исходным документом."),
    "Неполный месяц": ("Исключение: неполный месяц", "Даты покрывают часть календарного месяца", "Проверить дни начисления."),
}
ACTIONS = {
    "Нет норматива": "Запросить действующий норматив на этот месяц.",
    "Неизвестна дата действия норматива": "Уточнить дату действия версии.",
    "Неоднозначная версия норматива": "Согласовать единственную действующую запись.",
    "Несовпадение или неизвестность единиц": "Проверить единицы энергии в обеих выгрузках.",
    "Некорректная сумма без НДС или потребление": "Проверить исходные числовые поля.",
    "Магазин не найден": "Сверить ID со справочником магазинов.",
    **dict.fromkeys(("Нет поля: ID магазина", "Нет поля: период", "Нет поля: потребление"), "Проверить исходную выгрузку."),
}
MONTH_TEXT = {
    "декабрь": " Месяц: сверено 2 док.; энергия 1150 / 1000 кВт·ч, сумма 5600 / 5000 руб. без НДС; порог превышен.",
    "январь": (" Месяц: сверено 1 док.; энергия 500 / 800 кВт·ч, сумма 2100 / 4000 руб. без НДС; в пределах порога."
               " Вне итога: 1; требуется ручная сверка состава месяца."),
}


def numeric(cell):
    return Decimal(cell) if cell else None


def reference_tables():
    details, registry, log = [], [], []
    with LABELS.open(encoding="utf-8", newline="") as stream:
        for r in csv.DictReader(stream, delimiter="\t"):
            line, rule = int(r["строка"]), int(r["правило"])
            store, doc = r["магазин"] or None, r["документ"]
            period = date.fromisoformat(r["период"] + "-01") if r["период"] else None
            qty, net = numeric(r["кВтч"]), numeric(r["руб_без_НДС"])
            decision = r["решение"]
            if decision in ("В норме", "Превышение"):
                plan_qty, plan_net = numeric(r["норма_кВтч"]), numeric(r["норма_руб"])
                deltas = [numeric(r[key]) for key in ("дельта_кВтч", "доля_кВтч", "дельта_руб", "доля_руб")]
                calc = [plan_qty, plan_net, r["версия"], *deltas]
                status = decision
                reason = (f"Энергия {qty} / {plan_qty} кВт·ч, сумма {net} / {plan_net} руб. без НДС. "
                          "Пороги 10% и 10%." + MONTH_TEXT.get(r["итог_месяца"], ""))
            else:
                status, reason, action = TRAPS[decision] if decision in TRAPS else (QUERY, decision, ACTIONS[decision])
                calc = [None] * 7
                registry.append([line, store, period, doc, status, reason, action])
            details.append([store, period, qty, net, *calc, status, reason])
            log.append([line, doc, store, period, rule, status, reason])
    return [("Отклонения", DETAIL, details), ("Реестр исключений", REG, registry), ("Журнал решений", LOG, log)]


def generate(folder):
    bills, rates, stores = input_tables()
    # Перестановка меняет физическое расположение колонок, сохраняя заголовки и значения.
    for name, sheet, headers, rows, order in (
        ("Документы", "Декабрь и январь", CHARGES, bills, (6, 0, 3, 5, 8, 11, 9, 7, 1, 10, 4, 12, 2, 13)),
        ("Планы", "Утверждённые версии", NORMS, rates[::-1], (5, 6, 1, 0, 4, 2, 7, 3)),
        ("Справочник", "Северная сеть", STORES, stores, (1, 5, 0, 4, 2, 6, 3)),
    ):
        workbook(folder / "Вход" / (name + ".xlsx"),
                 [(sheet, [headers[i] for i in order], [[row[i] for i in order] for row in rows])])
    workbook(folder / "Эталон.xlsx", reference_tables())


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, default=HERE / "Зима")
    generate(parser.parse_args().out)
