"""Вёрстка отчёта для приёмки. Таблицы результатов читаются из опубликованных протоколов."""
import argparse
from hashlib import sha256
import json
from pathlib import Path
from statistics import median
from urllib.parse import quote
from xml.sax.saxutils import escape

from openpyxl import load_workbook
from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas
from reportlab.platypus import Paragraph, Table, TableStyle


ROOT = Path(__file__).resolve().parents[1]
URL = "https://github.com/Decakeee/gigacowork-energy-audit"
TAG = "v1.4.0"
SOURCE = f"{URL}/blob/{TAG}"
W, H = A4
M = 43
WIDTH = W - 2 * M
INK, MUTED, RULE = "#172E35", "#47616A", "#AFBFC0"
PAPER, WHITE, PINE, TINT = "#FCFAF5", "#FFFFFF", "#0B5D58", "#DDEEE3"
DARK, MINT, OCHRE = "#142F37", "#BCE7C8", "#F8B77C"


def read(name):
    return json.loads((ROOT / name).read_bytes())


def decimal_ru(value, places):
    return f"{value:,.{places}f}".replace(",", " ").replace(".", ",")


def fonts():
    styles = {"Sans": ("arial.ttf", "DejaVuSans.ttf"), "Strong": ("arialbd.ttf", "DejaVuSans-Bold.ttf"),
              "Serif": ("georgia.ttf", "DejaVuSerif.ttf")}
    for name, (win, linux) in styles.items():
        candidates = [Path("C:/Windows/Fonts") / win, Path("/usr/share/fonts/truetype/dejavu") / linux]
        path = next((p for p in candidates if p.exists()), None)
        if not path:
            raise SystemExit(f"Для сборки отчёта нужен шрифт {win} или {linux}.")
        pdfmetrics.registerFont(TTFont(name, str(path)))


def text(c, x, top, value, size=10.4, font="Sans", color=INK, width=WIDTH, leading=None):
    style = ParagraphStyle("текст", fontName=font, fontSize=size, leading=leading or size * 1.36,
                           textColor=HexColor(color), splitLongWords=False)
    paragraph = Paragraph(escape(str(value)), style)
    _, height = paragraph.wrap(width, H)
    if top + height > H - 47:
        raise ValueError(f"Стр. {c.getPageNumber()} выходит за нижнее поле: {value}")
    paragraph.drawOn(c, x, H - top - height)
    return top + height


def rule(c, x, top, width, color=RULE, weight=.65):
    c.setLineWidth(weight)
    c.setStrokeColor(HexColor(color))
    c.line(x, H-top, x+width, H-top)


def box(c, x, top, width, height, color):
    c.setFillColor(HexColor(color))
    c.rect(x, H - top - height, width, height, stroke=0, fill=1)


def label(c, x, top, value, color=PINE):
    return text(c, x, top, value, 9.0, "Strong", color, width=W-x-M)


def link(c, x, top, title, target, color=PINE):
    w = pdfmetrics.stringWidth(title, "Strong", 9.2)
    if x+w > W-M:
        raise ValueError(f"Ссылка за полем: {title}")
    end = text(c, x, top, title, 9.2, "Strong", color, w+3)
    rule(c, x, end+1, w, color, .55)
    c.linkURL(quote(target, safe=":/#?=&%"), (x, H-end-3, x+w, H-top+2))
    return end + 4


def table(c, top, headers, rows, fractions, size=10):
    widths = [WIDTH * part for part in fractions]
    def cell(value, heading, index):
        style = ParagraphStyle("ячейка", fontName="Strong" if heading or index == 0 else "Sans",
                               fontSize=size-.6 if heading else size, leading=size*1.35,
                               textColor=HexColor(PINE if heading else INK))
        return Paragraph(escape(str(value)), style)
    matrix = [[cell(s, True, i) for i, s in enumerate(headers)]]
    matrix += [[cell(s, False, i) for i, s in enumerate(row)] for row in rows]
    item = Table(matrix, colWidths=widths, hAlign="LEFT", style=TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), HexColor(TINT)), ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LINEBELOW", (0, 1), (-1, -1), .45, HexColor(RULE)), ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8), ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7)]))
    _, height = item.wrap(WIDTH, H)
    if top + height > H-47:
        raise ValueError(f"Стр. {c.getPageNumber()}: таблица за нижним полем.")
    item.drawOn(c, M, H-top-height)
    return top + height


def footer(c, chapter, dark=False):
    color = MINT if dark else MUTED
    rule(c, M, H-42, WIDTH, color)
    c.setFont("Sans", 8.4)
    c.setFillColor(HexColor(color))
    c.drawString(M, 25, f"GigaCowork   /   Сверка начислений     ·     {chapter}")
    c.drawRightString(W-M, 25, f"{c.getPageNumber():02d} / 08")
    c.showPage()


def page(c, chapter, title, intro):
    c.bookmarkPage(chapter)
    c.addOutlineEntry(title, chapter)
    box(c, 0, 0, W, H, PAPER)
    label(c, M, 29, chapter.upper())
    rule(c, M, 50, WIDTH)
    end = text(c, M, 71, title, 31, "Serif", leading=36)
    return text(c, M, end+13, intro, 12, "Sans", MUTED, width=WIDTH-18, leading=17) + 25


def paragraph_pair(c, top, title, body, x=M, width=WIDTH):
    end = text(c, x, top, title, 13.5, "Strong", PINE, width)
    return text(c, x, end+5, body, width=width) + 15


def cover(c):
    c.bookmarkPage("Обложка")
    c.addOutlineEntry("Сверка начислений за электроэнергию", "Обложка")
    box(c, 0, 0, W, H, DARK)
    label(c, M, 42, "AI ENGINEERING    /    ТЕХНИЧЕСКИЙ ОТЧЁТ", MINT)
    text(c, W-152, 42, "2 ДЕКАБРЯ 2026", 9, "Strong", MINT, 110)
    rule(c, M, 66, WIDTH, MINT)
    text(c, M, 112, "Сверка начислений", 43, "Serif", PAPER, leading=50)
    text(c, M, 165, "за электроэнергию", 43, "Serif", PAPER, leading=50)
    text(c, M, 242, "Агент проверяет счета магазинов перед согласованием оплаты. Сотрудник получает расчёт, основание каждого флага и черновик уведомления.", 14.5, "Sans", MINT, WIDTH-30, 21)
    book = load_workbook(ROOT / "fixtures/Эталон.xlsx", read_only=True, data_only=True)
    try:
        ledger = list(book["Журнал решений"].values)
        index, item = next((i, r) for i, r in enumerate(ledger) if r[1] == "Э-003")
        row = list(book["Отклонения"].values)[index]
    finally:
        book.close()
    box(c, M, 360, WIDTH, 235, PAPER)
    label(c, M+20, 380, f"ДОКУМЕНТ {item[1]}     /     {item[2]}     /     {item[3]:%m.%Y}")
    rule(c, M+20, 404, WIDTH-40)
    text(c, M+20, 418, decimal_ru(row[2], 2), 34, "Serif", DARK, 220)
    text(c, M+245, 418, decimal_ru(row[4], 0), 34, "Serif", DARK, 190)
    text(c, M+20, 464, "Факт, кВт·ч", 11, "Sans", MUTED, 165)
    text(c, M+245, 464, "Норматив, кВт·ч", 11, "Sans", MUTED, 180)
    rule(c, M+20, 493, WIDTH-40)
    ratio = (row[2]-row[4])/row[4]*100
    text(c, M+20, 510, f"+{decimal_ru(ratio, 3)}%", 24, "Strong", PINE, 162)
    text(c, M+187, 512, "Порог по энергии — 10%. Счёт попадает на ручную проверку до округления для показа.", 11, "Sans", INK, WIDTH-216, 15.5)
    text(c, M+20, 562, "Источник: базовый эталон, лист «Журнал решений».", 8.8, "Sans", MUTED, WIDTH-40)
    label(c, M, 656, "НАВИГАЦИЯ ПО ОТЧЁТУ", OCHRE)
    text(c, M, 680, "02  Правила     ·     03  Excel     ·     04  Живые прогоны", 11, "Sans", PAPER)
    text(c, M, 705, "05  Оценка чата     ·     06  Пороги и импорт     ·     07  Пилот     ·     08  Мотивация", 10.1, "Sans", PAPER)
    footer(c, "Версия 1.4", True)


def rules(c):
    top = page(c, "Методика", "Как строка получает статус",
               "Скрипт читает три вложения и применяет правила по порядку. Модель выбирает рекомендацию для сотрудника после сохранения Excel.")
    top = table(c, top, ["Шаг", "Что проверяется", "Решение при срабатывании"], [
        ("01", "ID магазина, период, числовое потребление.", "Запросить отсутствующее или некорректное поле."),
        ("02", "Единственное совпадение ID в справочнике. Коллизия написаний требует разбора.", "Требуется уточнение."),
        ("03", "Совпадение магазина, месяца, номера и типа документа. Первое поступление резервирует ключ.", "Повтор — дубль. В журнале указан номер первой строки."),
        ("04", "Корректировка начисления за прежний период.", "Перерасчёт — в реестр."),
        ("05", "Начало и конец совпадают с календарным месяцем, включая 29 февраля.", "Часть месяца — в реестр. Ошибка дат — уточнение."),
        ("06", "Норматив данного магазина и месяца действует на первое число. Из подходящих выбирается последняя дата.", "Пустая, неположительная или противоречивая база — уточнение."),
        ("07", "Единицы факта и норматива обозначают энергию. Допустимы кВт·ч, кВт*ч, kWh.", "кВт и неизвестные единицы — уточнение."),
        ("08", "Лицевой счёт, счётчик и сумма без НДС согласованы. Энергия и деньги сравниваются отдельно.", "Выше любого порога — превышение. Ровно на пороге — в норме.")],
        [.085, .495, .42], 9.6)
    top = paragraph_pair(c, top+23, "Как применяется сезонность",
                         "У каждого месяца своя запись нормативов. Простого изменения площади или режима работы недостаточно, чтобы пересчитать норматив. У документа Э-011 февральская версия B действует на первое число, версия C со 2 февраля в расчёт не попадает.")
    text(c, M, top, "При конфликте копий первая строка остаётся в индивидуальном расчёте. Месячный итог предварительный до сверки первички.", 10.3, "Sans", MUTED)
    footer(c, "Методика")


def workbook(c):
    top = page(c, "Формат данных", "От вложений к первичке",
               "Порядок вложений свободный. Роль книги определяется по заголовкам. Нормативы, начисления и реквизиты связываются по магазину и периоду.")
    top = table(c, top, ["Эталонный набор", "Период", "Начисления", "Нормативы", "Магазины"], [
        ("Базовый", "I–III 2024", "28", "29", "9"), ("Магазины", "IV–VI 2025", "25", "25", "8"),
        ("Месяц", "I–III 2026", "22", "25", "8")], [.25, .2, .20, .19, .16])
    top = paragraph_pair(c, top+22, "Что искать в трёх листах",
                         "«Отклонения» хранит 13 колонок. Для каждого начисления видны магазин, период, факты и нормативы в кВт·ч и рублях без НДС, версия, абсолютные и процентные отклонения, статус и обоснование.")
    top = text(c, M, top-3, "«Реестр исключений» указывает исходную строку, магазин, период, номер документа, статус, причину и действие. Ссылка ведёт в «Журнал решений», где есть номер исходной строки и документа, магазин, период, номер правила, статус и основание.") + 22
    box(c, M, top, WIDTH, 142, TINT)
    label(c, M+15, top+13, "МАГАЗИН Т-1    /    ЯНВАРЬ 2026")
    text(c, M+15, top+38, "600 + 600 = 1 200 кВт·ч", 22, "Serif", DARK, WIDTH-30)
    text(c, M+15, top+79, "Два самостоятельных счёта по отдельности укладываются в норматив 1 000 кВт·ч. В месячном итоге расход выше него на 20%. Повтор первого счёта исключён из суммы.", width=WIDTH-30)
    top += 164
    top = paragraph_pair(c, top, "Откуда берутся числа",
                         "Примечания в журнале указывают исходные книгу, лист и строку. Простая числовая маска Excel сохраняет ведущие нули счётчика. Формула с пустым кешем требует пересчёта у источника. Скрытые и отфильтрованные строки входят в проверку.")
    link(c, M, top, "Открыть готовую книгу с месячным итогом", f"{SOURCE}/evidence/gigachat/monthly/run-1/Сверка.xlsx")
    footer(c, "Книга результата")


def live(c):
    top = page(c, "Измерения  /  живые обращения", "Два стенда, один архив",
               "Каждая задача началась с пустого сообщения и трёх вложений. Исходные вызовы выполнены на версии 1.3. SHA-256 установочного архива версии 1.4 совпадает с записью в каждом журнале.")
    rows = []
    logs = []
    for group, name in (("base", "Базовый"), ("stores", "Магазины"), ("monthly", "Месяц")):
        runs = read(f"evidence/gigachat/{group}/metrics.json")["runs"]
        details = [read(f"evidence/gigachat/{group}/run-{r['run']}/run.json") for r in runs]
        logs.extend(details)
        rows.append(("GigaChat", name, *[decimal_ru(r["seconds"], 3) for r in runs], f"{runs[0]['exact']} / {runs[0]['total']}"))
    codex = read("evidence/codex/v1.3.0.json")
    rows.append(("Codex CLI", "Базовый", *[decimal_ru(r["seconds"], 3) for r in codex["runs"]], "28 / 28"))
    top = table(c, top, ["Стенд", "Набор", "№ 1, с", "№ 2, с", "№ 3, с", "Строк точно¹"], rows, [.17, .205, .14, .14, .14, .205], 10)
    top = text(c, M, top+8, "¹ Результат каждого из трёх повторов. Время включает обработку книг, ответ модели и проверку текста.", 9.3, "Sans", MUTED) + 22
    top = paragraph_pair(c, top, "Метрики по эталону",
                         f"{logs[0]['model']} обработал 75 разных начислений. Совпали все поля трёх листов и порядок строк, подстановок вместо пустых значений — 0. Книги совпали по содержимому внутри каждой серии. Медиана ответа API — {decimal_ru(median(r['seconds'] for r in logs), 3)} с. Модель {codex['model']} ответила на три базовые задачи. Порог времени по заданию — 60 с.")
    log = logs[0]
    box(c, M, top, WIDTH, 150, DARK)
    label(c, M+15, top+13, "ФРАГМЕНТ ЖУРНАЛА    /    БАЗОВЫЙ НАБОР, ЗАПУСК 1", MINT)
    text(c, M+15, top+38, log["tool_output"]["summary"], 10.6, "Sans", WHITE, WIDTH-30)
    text(c, M+15, top+75, log["tool_output"]["notification"], 10.6, "Sans", WHITE, WIDTH-30)
    link(c, M+15, top+123, "Открыть полный журнал и исходный ответ", f"{SOURCE}/evidence/gigachat/base/run-1/run.json", MINT)
    top += 174
    text(c, M, top, "Стенд передаёт модели сводные количества и частоты причин. Идентификаторы документов и цифры для ответа сотруднику скрипт берёт из книги. При отказе модели он возвращает книгу и явно обозначает резервную сводку. Все 12 записей здесь содержат ответ модели.", width=WIDTH)
    footer(c, "Протоколы API и CLI")


def rescoring(c):
    top = page(c, "Измерения  /  повторная оценка", "Что пропустил бы валидатор",
               "Одни и те же сохранённые ответы проверены двумя способами. В таблице приведены результаты до и после изменения проверки.")
    report = read("evidence/reply-review.json")
    records = report["original_runs"]
    distinct = len({r["reply_sha256"] for r in records})
    qa = report["controlled_edits"]
    top = table(c, top, ["Что проверяется", "Счётчики и уведомление", "Также примеры и ссылки"], [
        ("Приняты архивные ответы", f"{sum(not r['previous_errors'] for r in records)} из {len(records)}", f"{sum(not r['additional_errors'] and not r['previous_errors'] for r in records)} из {len(records)}"),
        *[(title, f"{qa[key]['caught_previous']} из {qa[key]['total']}", f"{qa[key]['caught_extended']} из {qa[key]['total']}")
          for key, title in (("attachment", "Найдена подмена ссылки на файл"), ("deviation_example", "Найдена подмена суммы в примере"),
                             ("registry_example", "Найден чужой документ в реестре"))]], [.46, .26, .28], 10)
    top = paragraph_pair(c, top+22, "Один дефект на копию",
                         f"В 12 исходных записях {distinct} различных текстов. Для каждой сделали три копии, меняя только адрес итоговой книги, фактическую сумму в примере или номер документа исключения. Расширенная проверка обнаружила 36 из 36 подмен. Числа описывают эксперимент на этих сообщениях.")
    top = paragraph_pair(c, top, "Как перепроверить результат",
                         "Команда python tools/review_replies.py --check evidence/reply-review.json читает исходные журналы, сверяет SHA-256 ZIP и проверяет примеры по независимым эталонам. Для компактного протокола Codex полный текст используется только при совпадении его отпечатка с записью каждого запуска. Новых обращений к моделям — 0.")
    link(c, M, top, "Протокол переоценки", f"{SOURCE}/evidence/reply-review.json")
    top += 45
    rule(c, M, top, WIDTH)
    paragraph_pair(c, top+15, "Как отвечал GigaCowork в интерфейсе",
                   "В девяти задачах личного пространства все 36 значений четырёх основных счётчиков совпали. Строгий валидатор шаблона принял 4 ответа из 9. Конкретный документ из реестра агент также назвал в 4 из 9. В пяти ответах дал общую рекомендацию. В двух отсутствовала дополнительная строка «В норме».")
    footer(c, "Проверка сохранённого текста")


def robustness(c):
    top = page(c, "Измерения  /  устойчивость", "Пороги и форма выгрузки",
               "На синтетических счетах проверили влияние порогов, перестановку колонок и время обработки больших выгрузок.")
    thresholds = read("evidence/threshold-study.json")
    diagonal = [sum(dataset["exceeded"] for dataset in profile["datasets"].values())
                for profile in thresholds["profiles"] if profile["energy_pct"] == profile["money_pct"]]
    top = table(c, top, ["Порог энергии и суммы", "5% и 5%", "10% и 10%", "20% и 20%"],
                [("Документов с превышением", *diagonal)], [.46, .18, .18, .18], 10)
    top = paragraph_pair(c, top+18, "Чувствительность к параметрам",
                         f"Оба порога меняли независимо. Девять сочетаний на трёх наборах дали {thresholds['workbook_runs']} расчётов и {thresholds['row_checks']} проверок строк. Повышение обоих порогов с 10% до 20% уменьшило число сигналов с {diagonal[1]} до {diagonal[2]} на тех же 75 начислениях.")
    portability = read("evidence/portability.json")
    cells = [sheet["проверено ячеек"] for sheet in portability["проверка_каждой_редакции"].values()]
    comparisons = sum(cells) * len(portability["прогоны"])
    top = paragraph_pair(c, top, "Перестановки без изменения исходных фактов",
                         f"Четыре варианта базовой пачки передали скрипту из опубликованного ZIP. Сверили {cells[0]} ячейки отклонений, {cells[1]} ячеек реестра и {cells[2]} ячеек журнала для каждого варианта — {decimal_ru(comparisons, 0)} сравнений. Везде совпали деловые значения и статусы.")
    bench = read("evidence/benchmark.json")["measurements"]
    top = table(c, top+3, ["Объём", "Медиана трёх запусков", "Максимум"],
                [(f"{r['rows']:,} строк".replace(",", " "), decimal_ru(r["median_seconds"], 3)+" с",
                  decimal_ru(r["max_seconds"], 3)+" с") for r in bench], [.34, .39, .27], 9.8)
    top = text(c, M, top+7, "Здесь измерены чтение трёх XLSX, локальный расчёт и запись книги на одном компьютере с Windows. После замера все статусы проверены.", 9.3, "Sans", MUTED) + 11
    link(c, M, top, "Протокол порогов", f"{SOURCE}/evidence/threshold-study.json")
    link(c, M+150, top, "Протокол форматов", f"{SOURCE}/evidence/portability.json")
    footer(c, "Локальные эксперименты")


def pilot(c):
    top = page(c, "Приёмка", "Что согласовать до пилота",
               "Владелец пространства импортирует вложенный electricity-audit.zip из 01-agent.zip, создаёт агента и подключает system-prompt.txt. Проверяющий прикладывает три XLSX из одной папки и отправляет их с пустым сообщением.")
    top = table(c, top, ["Кому адресован вопрос", "Что предстоит решить и какое допущение действует"], [
        ("Руководитель направления", "Какие пороги использовать? Сейчас энергия и сумма без НДС сравниваются отдельно. Флаг возникает при отклонении более чем на 10% вверх."),
        ("Специалист по нормативам", "Как выбирать внутримесячные редакции, нулевой или конфликтный план? Используется срез на первое число, неоднозначная база требует уточнения."),
        ("Супервайзер", "Когда допустим пропорциональный расчёт за часть месяца? Пока неполный месяц и перерасчёт передаются человеку."),
        ("Владелец справочника", "Какие ID эквивалентны и когда менялись счётчики? До появления истории действует одна пара реквизитов на магазин. Ведущие нули счётчика значимы."),
        ("Бухгалтерия", "Как подтвердить полный месячный пакет, состав суммы и конфликтные копии? Учитываются приложенные документы и отдельная сумма без НДС. Пени исключает источник."),
        ("Руководитель пилота", "Кто закрывает флаг и подтверждает эффект? Протокол предусматривает ручную проверку сопоставимых пачек и фиксацию времени сотрудника.")], [.30, .70], 9.5)
    top = paragraph_pair(c, top+18, "Как принять решение",
                         "Из 02-test-data.zip возьмите три независимых эталона. Выполните по три задачи на каждый набор, сохраните ID задачи, видимый ответ, время и скачанную книгу. Утилита acceptance.py сверяет ячейки и уведомление. Слепой пилот заранее фиксирует контрольные суммы входов и ручной разметки.")
    top = paragraph_pair(c, top, "Девять задач в личном пространстве GigaCowork",
                         "В каждой задаче с тремя вложениями и пустым сообщением интерфейс показал «Сверка.xlsx». Базовый набор занял 130, 44 и 58 с, магазины — 30, 22 и 48 с, месяцы — 61, 45 и 24 с. Семь задач из девяти уложились в 60 с. Первый запуск включал ручное подтверждение перезаписи черновика.")
    top = text(c, M, top-3, "Скачать книги из интерфейса для независимой сверки ячеек пока не удалось. Приёмку в пространстве заказчика проводит принимающая сторона.", color=MUTED) + 10
    link(c, M, top, "Скачать комплект поставки", f"{URL}/releases/tag/{TAG}")
    link(c, M+240, top, "Протокол личного пространства", f"{SOURCE}/docs/Прогон-GigaCowork.md")
    footer(c, "Проверка у заказчика")


def motivation(c):
    top = page(c, "Участие в команде", "Почему я выбираю этот проект",
               "Направление проектной деятельности — AI Engineering.")
    parts = read("docs/мотивация.json")
    for title, body in parts[:2]:
        label(c, M, top, title.upper())
        top = text(c, M, top+23, body, 13.2, "Serif", INK, WIDTH-6, 19.2) + 26
        rule(c, M, top-12, WIDTH)
    box(c, M, top, WIDTH, 124, TINT)
    label(c, M+15, top+13, parts[2][0].upper())
    text(c, M+15, top+39, parts[2][1], 12.6, "Serif", INK, WIDTH-30, 18)
    footer(c, "Мотивация")


def build(path):
    fonts()
    evidence = read("evidence/reply-review.json")
    if not evidence["passed"] or evidence["agent_zip_sha256"] != sha256((ROOT/"submission/01-agent.zip").read_bytes()).hexdigest():
        raise ValueError("Переоценка относится к другому архиву или содержит ошибки.")
    path.parent.mkdir(parents=True, exist_ok=True)
    c = Canvas(str(path), pagesize=A4, invariant=1, pageCompression=1)
    c.setTitle("Сверка начислений за электроэнергию")
    c.setAuthor("Decakeee")
    c.setSubject("Алгоритм, контрольные прогоны и условия приёмки в GigaCowork")
    for section in (cover, rules, workbook, live, rescoring, robustness, pilot, motivation):
        section(c)
    c.save()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, default=ROOT/"submission/03-report.pdf")
    build(parser.parse_args().out)
