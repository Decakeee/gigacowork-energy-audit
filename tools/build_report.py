"""Вёрстка отчёта для приёмки. Таблицы результатов читаются из опубликованных протоколов."""
import argparse
from collections import Counter
import csv
from datetime import datetime
from hashlib import sha256
import json
from pathlib import Path
import re
from statistics import median
from urllib.parse import quote
from xml.sax.saxutils import escape

from openpyxl import load_workbook
from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.pdfdoc import PDFArray, PDFDictionary, PDFName, PDFStream, PDFString
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas
from reportlab.platypus import Paragraph, Table, TableStyle

from check_delivery_trial import verify_trial


ROOT = Path(__file__).resolve().parents[1]
URL = "https://github.com/Decakeee/gigacowork-energy-audit"
VERSION = "v1.6.0"
NATIVE_RECORD = ROOT / "evidence/gigacowork/downloads.json"
def native_release(record):
    """Версия поставки. Завершение наблюдения само по себе не подтверждает качество выдачи."""
    required = ("workbooks_passed", "exact_bodies_passed", "first_click_downloads",
                "no_confirmations", "first_response_cards", "direct_without_confirmation")
    if (record.get("complete_series") and len(record["reply_checks"]) == 13
            and all(record["aggregate"].get(field) == 13 for field in required)):
        return VERSION
    return VERSION + "-rc.2"


native_record = json.loads(NATIVE_RECORD.read_bytes()) if NATIVE_RECORD.exists() else {}
TRIAL_FOLDER = ROOT / "evidence/gigacowork-delivery-d"
trial = None
if (TRIAL_FOLDER / "result.json").exists():
    trial = verify_trial(TRIAL_FOLDER, ROOT / "submission/01-agent.zip")
    if trial != json.loads((TRIAL_FOLDER / "result.json").read_bytes()):
        raise ValueError("Опубликованный итог серии D расходится с фактическими книгами.")
TAG = VERSION if trial and trial["passed"] else native_release(native_record)
WORKING_SNAPSHOT = TAG != VERSION and (ROOT / "evidence/gigacowork-recovery/downloads.json").exists()
SOURCE = f"{URL}/blob/{'main' if WORKING_SNAPSHOT else TAG}"
HISTORY = f"{URL}/blob/v1.5.0"
RC_ARCHIVE = "73a54703e990959b57f8b11c9a2a5275229ebcf0f5ec774a12b425daecd67dca"
SERIES_B_PLAN = "924600a9c6b4bd56f8bf4003cf8c441313c7d1d4ad2732036eee3cf34f76bbe5"
GROUPS = (("base", "Базовый"), ("stores", "Магазины"), ("monthly", "Месяц"), ("winter", "Зима"))
W, H = A4
M = 43
WIDTH = W - 2 * M
INK, MUTED, RULE = "#24272B", "#464D55", "#B7BDC3"
NAVY, TINT = "#193853", "#F2F4F6"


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
    # Не разрываем разряды суммы или количества энергии на границе строки.
    rendered = re.sub(r"(?<=\d) (?=\d{3}(?:[.,\s%]|$))", "\u00a0", str(value))
    paragraph = Paragraph(escape(rendered), style)
    _, height = paragraph.wrap(width, H)
    if top + height > H - 47:
        raise ValueError(f"Стр. {c.getPageNumber()} выходит за нижнее поле: {value}")
    paragraph.drawOn(c, x, H - top - height)
    return top + height


def rule(c, x, top, width, color=RULE, weight=.65):
    c.setLineWidth(weight)
    c.setStrokeColor(HexColor(color))
    c.line(x, H-top, x+width, H-top)


def label(c, x, top, value, color=NAVY):
    return text(c, x, top, value, 9.0, "Strong", color, width=W-x-M)


def link(c, x, top, title, target, color=NAVY):
    if WORKING_SNAPSHOT:
        # Автономный PDF открывают из облачной папки с двумя ZIP.
        # Для внешних ссылок явно указываем, к какому публичному срезу они ведут.
        if target == f"{URL}/releases/tag/{TAG}":
            title = "Опубликованный предрелиз rc.2"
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
                               textColor=HexColor(NAVY if heading else INK))
        return Paragraph(escape(str(value)), style)
    matrix = [[cell(s, True, i) for i, s in enumerate(headers)]]
    matrix += [[cell(s, False, i) for i, s in enumerate(row)] for row in rows]
    item = Table(matrix, colWidths=widths, hAlign="LEFT", style=TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), HexColor(TINT)), ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LINEABOVE", (0, 0), (-1, 0), .75, HexColor(RULE)),
        ("LINEBELOW", (0, 0), (-1, 0), .75, HexColor(RULE)),
        ("LINEBELOW", (0, 1), (-1, -1), .45, HexColor(RULE)), ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8), ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7)]))
    _, height = item.wrap(WIDTH, H)
    if top + height > H-47:
        raise ValueError(f"Стр. {c.getPageNumber()}: таблица за нижним полем.")
    item.drawOn(c, M, H-top-height)
    return top + height


def footer(c, chapter):
    rule(c, M, H-42, WIDTH)
    c.setFont("Sans", 8.4)
    c.setFillColor(HexColor(MUTED))
    c.drawString(M, 25, f"GigaCowork   /   Сверка начислений     ·     {chapter}")
    c.drawRightString(W-M, 25, f"{c.getPageNumber():02d} / 11")
    c.showPage()


def page(c, chapter, title, intro):
    c.bookmarkPage(chapter)
    c.addOutlineEntry(title, chapter)
    label(c, M, 29, chapter.upper())
    rule(c, M, 50, WIDTH)
    end = text(c, M, 71, title, 31, "Serif", NAVY, leading=36)
    return text(c, M, end+13, intro, 12, "Sans", MUTED, width=WIDTH-18, leading=17) + 25


def paragraph_pair(c, top, title, body, x=M, width=WIDTH):
    end = text(c, x, top, title, 13.5, "Strong", NAVY, width)
    return text(c, x, end+5, body, width=width) + 15


def cover(c):
    c.bookmarkPage("Обложка")
    c.addOutlineEntry("Сверка начислений за электроэнергию", "Обложка")
    label(c, M, 42, "AI ENGINEERING    /    РАБОЧИЙ ОТЧЁТ" if WORKING_SNAPSHOT else "AI ENGINEERING    /    ТЕХНИЧЕСКИЙ ОТЧЁТ")
    text(c, W-152, 42, f"ВЕРСИЯ {TAG[1:]}", 9, "Strong", NAVY, 110)
    rule(c, M, 66, WIDTH)
    text(c, M, 112, "Сверка начислений", 43, "Serif", NAVY, leading=50)
    text(c, M, 165, "за электроэнергию", 43, "Serif", NAVY, leading=50)
    text(c, M, 242, "Агент проверяет счета магазинов перед согласованием оплаты. Сотрудник получает расчёт, основание каждого флага и черновик уведомления.", 14.5, "Sans", INK, WIDTH-30, 21)
    if trial and trial["passed"]:
        end = text(c, M, 312, f"Личное пространство GigaCowork · серия D. С первого нажатия скачаны и сверены {trial['workbooks_passed']} из {trial['tasks']} книг.", 9.5, "Strong", NAVY)
        text(c, M, end + 4, f"Шаблону дословно соответствуют {trial['exact_bodies_passed']} ответов. Проверено {trial['exact_rows_across_runs']} строк с учётом повторных запусков.", 9.5, color=MUTED)
    elif WORKING_SNAPSHOT:
        total = len(native_record["reply_checks"])
        counts = native_record["aggregate"]
        end = text(c, M, 312, f"Архив 1.6.0-rc.2, серия B. С эталоном совпали {counts['workbooks_passed']} из {total} книг. С первого нажатия скачались {counts['first_click_downloads']} из {total}.", 9.5, "Strong", NAVY)
        sequential = ROOT / "evidence/gigacowork-serial/downloads.json"
        if sequential.is_file():
            record = json.loads(sequential.read_bytes())
            text(c, M, end + 4, f"Последовательная серия C. Завершено задач: {len(record['reply_checks'])} из {record['planned_tasks']}. Книг с первого нажатия: {record['aggregate']['first_click_downloads']}.", 9.5, color=MUTED)
    book = load_workbook(ROOT / "fixtures/Эталон.xlsx", read_only=True, data_only=True)
    try:
        ledger = list(book["Журнал решений"].values)
        index, item = next((i, r) for i, r in enumerate(ledger) if r[1] == "Э-003")
        row = list(book["Отклонения"].values)[index]
    finally:
        book.close()
    rule(c, M, 360, WIDTH, NAVY, 1)
    label(c, M+20, 380, f"ДОКУМЕНТ {item[1]}     /     {item[2]}     /     {item[3]:%m.%Y}")
    rule(c, M+20, 404, WIDTH-40)
    text(c, M+20, 418, decimal_ru(row[2], 2), 34, "Serif", INK, 220)
    text(c, M+245, 418, decimal_ru(row[4], 0), 34, "Serif", INK, 190)
    text(c, M+20, 464, "Факт, кВт·ч", 11, "Sans", MUTED, 165)
    text(c, M+245, 464, "Норматив, кВт·ч", 11, "Sans", MUTED, 180)
    rule(c, M+20, 493, WIDTH-40)
    ratio = (row[2]-row[4])/row[4]*100
    text(c, M+20, 510, f"+{decimal_ru(ratio, 3)}%", 24, "Strong", NAVY, 162)
    text(c, M+187, 512, "Порог по энергии — 10%. Счёт попадает на ручную проверку до округления для показа.", 11, "Sans", INK, WIDTH-216, 15.5)
    text(c, M+20, 562, "Источник: базовый эталон, лист «Журнал решений».", 8.8, "Sans", MUTED, WIDTH-40)
    rule(c, M, 595, WIDTH)
    label(c, M, 648, "СОДЕРЖАНИЕ")
    text(c, M, 672, "02  Правила    ·    03  Excel    ·    04  Зимний набор    ·    05  API и CLI", 10.6)
    text(c, M, 696, "06  GigaCowork    ·    07  Сравнение серий    ·    08  Ответы в чате    ·    09  Пороги", 10.4)
    text(c, M, 720, "10  Пилот    ·    11  Мотивация", 10.4)
    footer(c, f"Версия {TAG[1:]}")


def rules(c):
    top = page(c, "Методика", "Как строка получает статус",
               "Скрипт читает три вложения, применяет правила по порядку и определяет статус каждой строки. Модель выбирает формулировку рекомендации для сотрудника.")
    top = table(c, top, ["Шаг", "Что проверяется", "Решение при срабатывании"], [
        ("01", "ID магазина, период, числовое потребление.", "Запросить отсутствующее или некорректное поле."),
        ("02", "Единственное совпадение ID в справочнике. Коллизия написаний требует разбора.", "Требуется уточнение."),
        ("03", "Совпадение магазина, месяца, номера и типа документа. Первое поступление резервирует ключ.", "Повтор — дубль. В журнале указан номер первой строки."),
        ("04", "Корректировка начисления за прежний период.", "Перерасчёт — в реестр."),
        ("05", "Начало и конец совпадают с календарным месяцем, включая 29 февраля.", "Часть месяца — в реестр. Ошибка дат — уточнение."),
        ("06", "Норматив данного магазина и месяца действует на первое число. Из подходящих выбирается последняя дата.", "Пустая, неположительная или противоречивая база — уточнение."),
        ("07", "Единицы факта и норматива обозначают энергию. Допустимы кВт·ч, кВт*ч, kWh.", "кВт и неизвестные единицы — уточнение."),
        ("08", "Факт и норматив сравниваются отдельно по энергии и по сумме без НДС.", "Выше любого порога — превышение. Ровно на пороге — в норме.")],
        [.085, .495, .42], 9.6)
    top = paragraph_pair(c, top+12, "Допущение о реквизитах",
                         "У полного основного начисления после шага 5 сверяются лицевой счёт и счётчик. При расхождении строка требует уточнения. Приоритет этого случая при нескольких ошибках должен подтвердить заказчик.")
    top = paragraph_pair(c, top, "Как применяется сезонность",
                         "У каждого месяца своя запись нормативов. У документа Э-011 февральская версия B действует на первое число, версия C со 2 февраля в расчёт не попадает.")
    text(c, M, top, "При конфликте копий первая строка остаётся в индивидуальном расчёте. Месячный итог предварительный до сверки первички.", 10.3, "Sans", MUTED)
    footer(c, "Методика")


def workbook(c):
    top = page(c, "Формат данных", "От вложений к первичке",
               "Порядок вложений свободный. Роль книги определяется по заголовкам. Нормативы, начисления и реквизиты связываются по магазину и периоду.")
    top = table(c, top, ["Эталонный набор", "Период", "Начисления", "Нормативы", "Магазины"], [
        ("Базовый", "I–III 2024", "28", "29", "9"), ("Магазины", "IV–VI 2025", "25", "25", "8"),
        ("Месяц", "I–III 2026", "22", "25", "8"),
        ("Зима", "XII 2025 – I 2026", "28", "25", "10")], [.23, .23, .19, .19, .16], 9.5)
    gold = load_workbook(ROOT/"fixtures/Эталон.xlsx", read_only=True, data_only=True)
    try:
        columns = [(sheet.title, " · ".join(next(sheet.values))) for sheet in gold]
    finally:
        gold.close()
    top = paragraph_pair(c, top+15, "Порядок колонок в книге", "Названия приведены слева направо по независимому эталону.")
    top = table(c, top-6, ["Лист", "Заголовки в порядке выдачи"], columns, [.245, .755], 8.8)
    top += 16
    rule(c, M, top, WIDTH)
    label(c, M+15, top+13, "МАГАЗИН Т-1    /    ЯНВАРЬ 2026")
    text(c, M+15, top+38, "600 + 600 = 1 200 кВт·ч", 22, "Serif", NAVY, WIDTH-30)
    text(c, M+15, top+74, "Оба счёта укладываются в норматив 1 000 кВт·ч, а расход за месяц выше него на 20%. Повтор первого счёта исключён из суммы.", width=WIDTH-30)
    rule(c, M, top+118, WIDTH)
    top += 132
    top = paragraph_pair(c, top, "Откуда берутся числа",
                         "Примечания в журнале указывают исходные книгу, лист и строку. Простая числовая маска Excel сохраняет ведущие нули счётчика. Формула с пустым кешем требует пересчёта у источника. Скрытые и отфильтрованные строки входят в проверку.")
    link(c, M, top, "Открыть готовую книгу с месячным итогом", f"{SOURCE}/evidence/gigachat/monthly/run-1/Сверка.xlsx")
    footer(c, "Книга результата")


def winter(c):
    with (ROOT / "fixtures/Зима/Разметка.tsv").open(encoding="utf-8-sig", newline="") as stream:
        annotations = list(csv.DictReader(stream, delimiter="\t"))
    counts = Counter(row["решение"] for row in annotations)
    exceptional = sum(row["правило"] in {"3", "4", "5"} for row in annotations)
    top = page(c, "Контрольные данные", "От декабря к январю",
               "Зимнюю пачку подготовили отдельно от трёх исходных наборов. Для каждой строки в открытой разметке заданы ожидаемые правило, решение и расчётные значения.")
    top = table(c, top, ["Начислений", "В норме", "Превышения", "Исключения", "Уточнить"], [
        (len(annotations), counts["В норме"], counts["Превышение"], exceptional,
         len(annotations) - counts["В норме"] - counts["Превышение"] - exceptional)],
        [.20, .17, .23, .23, .17])
    top = paragraph_pair(c, top+23, "Тот же номер документа в другом месяце",
                         "У СЕВ-01 счёт СК-41 за декабрь равен 1 100 кВт·ч при нормативе 1 000. Ровно 10% укладываются в порог. В январе тот же номер относится к другому месяцу. При факте 900 и новой норме 800 кВт·ч отклонение составляет 12,5%.")
    top = paragraph_pair(c, top, "Проверка точности до округления",
                         "У СЕВ-02 декабрьский расход 1 100,01 кВт·ч превышает границу 1 100. В январе сумма без НДС 4 400,01 руб. пересекает границу 4 400 руб. Обе строки должны получить флаг, даже если на экране процент округлён.")
    top = paragraph_pair(c, top, "Два счёта и повтор",
                         "За декабрь у СЕВ-06 есть счета на 600 и 550 кВт·ч и повтор первого счёта. Отдельные документы укладываются в норматив, их совместный расход 1 150 кВт·ч превышает месячную норму 1 000. Дубль уходит в реестр.")
    metrics = read("evidence/document-metrics.json")
    if not metrics["passed"] or metrics["agent_zip_sha256"] != sha256((ROOT/"submission/01-agent.zip").read_bytes()).hexdigest():
        raise ValueError("Проверка точности документов не соответствует архиву агента.")
    micro = metrics["micro"]
    total_rows = sum(group["runs"][0]["rows_total"] for group in metrics["datasets"].values())
    top = paragraph_pair(c, top, "Сколько отдельных документов потребовали проверки",
                         f"На четырёх наборах {total_rows} строки начислений относятся к {micro['documents']} документам. По ручной разметке нужно проверить {micro['tp'] + micro['fn']}. Агент выявил {micro['tp']} из них. Ложных флагов — {micro['fp']}, пропущенных — {micro['fn']}. Точность и полнота составили {micro['precision']:.0%} и {micro['recall']:.0%}. Каждый документ учтён один раз.")
    top = paragraph_pair(c, top, "Как повторить проверку",
                         "Приложите три входные книги из зимнего комплекта. Эталон оставьте у проверяющего. Сопоставьте все ячейки отчёта с эталоном и повторите запуск ещё дважды. Таблица разметки хранит ожидаемые значения отдельно от программы сверки.")
    link(c, M, top, "Открыть построчную зимнюю разметку", f"{SOURCE}/fixtures/Зима/Разметка.tsv")
    link(c, M+260, top, "Метрики по документам", f"{SOURCE}/evidence/document-metrics.json")
    footer(c, "Независимый зимний набор")


def live(c, preview=False):
    top = page(c, f"Измерения  /  версия {TAG[1:]}", "Прогоны текущего выпуска",
               "Агент получает пустое сообщение и три книги. Отсчёт времени на стенде включает обработку файлов, обращение к модели и проверку текста. Сохранённый Excel сравнивается с отдельным эталоном по всем полям.")
    codex_path = f"evidence/codex/{VERSION}.json"
    if preview and not all((ROOT / path).exists() for path in (codex_path, "evidence/gigachat/winter/metrics.json")):
        paragraph_pair(c, top, "Предварительная вёрстка", "Таблица заполняется после записи журналов текущей версии.")
        footer(c, "Ожидаются новые измерения")
        return
    rows = []
    logs = []
    package_hash = sha256((ROOT / "submission/01-agent.zip").read_bytes()).hexdigest()
    exact_checks = total_checks = invented = source_rows = flagged = 0
    for group, name in GROUPS:
        metrics = read(f"evidence/gigachat/{group}/metrics.json")
        runs = metrics["runs"]
        details = [read(f"evidence/gigachat/{group}/run-{r['run']}/run.json") for r in runs]
        if (len(runs) != 3 or not metrics["passed"] or not metrics["consistent"] or
                any(log["agent_zip_sha256"] != package_hash or log["reply_source"] != "model" for log in details)):
            raise ValueError(f"{name}: для текущего ZIP не подтверждены три успешных запуска модели.")
        logs.extend(details)
        exact = sum(r["exact"] for r in runs)
        total = sum(r["total"] for r in runs)
        exact_checks += exact
        total_checks += total
        invented += sum(r["invented"] for r in runs)
        source_rows += runs[0]["total"]
        flagged += details[0]["tool_output"]["exceeded"]
        rows.append(("GigaChat", name, *[decimal_ru(r["seconds"], 3) for r in runs], f"{exact} / {total}"))
    codex = read(codex_path)
    if (len(codex["runs"]) != 3 or codex["agent_zip_sha256"] != package_hash
            or not codex["passed"] or not codex["consistent"]
            or any(r["reply_source"] != "model" for r in codex["runs"])):
        raise ValueError("Протокол Codex не подтверждает три запуска текущего архива.")
    titles = dict(GROUPS)
    titles.update({"fixtures": "Базовый", "fixtures/Зима": "Зима", "fixtures/Магазины": "Магазины", "fixtures/Месяц": "Месяц"})
    cli_title = titles[codex["dataset"]]
    valid_cli = sum(r["exact"] for r in codex["runs"])
    total_cli = sum(r["total"] for r in codex["runs"])
    rows.append(("Codex CLI", cli_title, *[decimal_ru(r["seconds"], 3) for r in codex["runs"]], f"{valid_cli} / {total_cli}"))
    top = table(c, top, ["Стенд", "Набор", "№ 1, с", "№ 2, с", "№ 3, с", "Точно за серию"], rows, [.175, .175, .14, .14, .14, .23], 9.8)
    ordered = sorted(datetime.fromisoformat(r["started_utc"]) for r in logs)
    dates = "–".join(dict.fromkeys((ordered[0].strftime("%d.%m.%Y"), ordered[-1].strftime("%d.%m.%Y"))))
    top = paragraph_pair(c, top+16, f"GigaChat API · {dates}",
                         f"На {source_rows} разных начислениях получено {flagged} индивидуальных превышений. С учётом повторов все поля совпали в {exact_checks} из {total_checks} строк. Подстановок вместо пропусков — {invented}. Результаты каждой серии воспроизводимы. Для {logs[0]['model']} медиана составила {decimal_ru(median(r['seconds'] for r in logs), 3)} с.")
    top = paragraph_pair(c, top, "Codex CLI", f"Модель {codex['model']} прошла три запуска. Доли и время приведены по сохранённым журналам текущего архива.")
    rule(c, M, top, WIDTH)
    top = label(c, M, top+10, "ЗИМНИЙ НАБОР  /  УВЕДОМЛЕНИЕ ИЗ ПЕРВОГО ЗАПУСКА")
    log = logs[-3]
    top = text(c, M, top+7, log["tool_output"]["notification"], width=WIDTH) + 12
    link(c, M, top, "Открыть полный журнал и ответ модели", f"{SOURCE}/evidence/gigachat/winter/run-1/run.json")
    text(c, M, top+23, "Для проверки без сети полный журнал также приложен к этому PDF как gigachat-winter-run-1.json.", 9.3, color=MUTED)
    footer(c, "Протоколы API и CLI")


def native(c, preview=False):
    if trial and trial["passed"]:
        runs = json.loads((TRIAL_FOLDER / "replies.json").read_bytes())["runs"]
        top = page(c, "Измерения  /  личное пространство", "Работа в GigaCowork",
                   "3 декабря 2026 года оператор последовательно отправил 13 задач с пустым полем сообщения. В каждую приложил три входных XLSX. Эталон оставался у проверяющего.")
        rows = []
        for group, name in GROUPS:
            times = [r["seconds"] for r in runs if r["dataset"] == group]
            rows.append((name, len(times), ", ".join(str(t) for t in times), f"{len(times)} из {len(times)}"))
        top = table(c, top, ["Набор", "Задачи", "Время в интерфейсе, с", "Книга с первого клика"], rows, [.22,.14,.36,.28])
        top = paragraph_pair(c, top+19, "Что получил сотрудник",
                             f"Во всех {trial['tasks']} задачах первая карточка содержала отдельную книгу. Каждый файл появился в загрузках после одного нажатия. Сервис выдал {trial['exact_bodies_passed']} ответов по шаблону без дополнительной ссылки и запроса подтверждения.")
        top = paragraph_pair(c, top, "Проверка содержимого",
                             f"С независимыми эталонами совпали {trial['exact_rows_across_runs']} из {trial['total_rows_across_runs']} строк. Повторный расчёт по тому же архиву охватил {decimal_ru(trial['replayed_cells'], 0)} ячеек. В четвёртой базовой задаче исходная книга называлась «Сверка.xlsx».")
        top = paragraph_pair(c, top, "Как повторить проверку",
                             "Для каждого запуска сохранены книга, текст ответа, имя карточки, время нажатия и контрольная сумма файла. В ранних сериях A, B и C с первого нажатия подтверждены соответственно 10, 12 и 11 книг из 13.")
        link(c, M, top, "Скачать протокол и открыть книги", f"{URL}/tree/{TAG}/evidence/gigacowork-delivery-d")
        footer(c, "Нативная выдача Excel · серия D")
        return
    recovery_path = ROOT / "evidence/gigacowork-recovery/downloads.json"
    intro = ("Ниже — отдельная серия B после восстановления сервиса. " if recovery_path.exists() else "")
    top = page(c, "Измерения  /  личное пространство", "Работа в GigaCowork",
               intro + "Оператор выбирает агента и отправляет три XLSX при пустом поле сообщения. Время и текст фиксируются в интерфейсе. Каждую скачанную книгу сверяют с эталоном.")
    report_path = "evidence/gigacowork/downloads.json"
    if preview and (not (ROOT / report_path).is_file() or not read(report_path).get("reply_checks")
                    or read(report_path).get("agent_zip_sha256") != sha256((ROOT/"submission/01-agent.zip").read_bytes()).hexdigest()):
        paragraph_pair(c, top, "Предварительная вёрстка", "Ожидается независимая проверка скачанных книг.")
        footer(c, "Нативная выдача Excel")
        return
    evidence = read(report_path)
    # Время на экране включает ожидание сервиса и действия оператора.
    # Локальная пересборка даёт независимую проверку содержимого скачанного файла.
    runs = evidence["runs"]
    aggregate = evidence["aggregate"]
    observations = read("evidence/gigacowork/replies.json")
    package_hash = sha256((ROOT/"submission/01-agent.zip").read_bytes()).hexdigest()
    if any(source["agent_zip_sha256"] != package_hash for source in (observations, evidence)):
        raise ValueError("Нативные наблюдения относятся к другому архиву агента.")
    if not observations["runs"]:
        top = paragraph_pair(c, top, "Платформенная серия ожидается",
                             f"Заключительных ответов нового архива — 0 из {evidence['planned_tasks']}. " + observations["not_started_reason"] +
                             " Для этой версии время, дословность ответа, клики и качество скачанных с платформы книг пока не измерены.")
        top = table(c, top+4, ["Проверка", "Что зафиксировано"], [
            ("GigaCowork · текущий архив", "Наблюдавшихся ответов — 0. Скачанных книг — 0. Запланированы три задачи на каждом наборе и дополнительная базовая задача."),
            ("GigaChat API и Codex CLI", "Журналы, время и результаты проверки этого же архива представлены на предыдущей странице."),
            ("Полная серия кандидата 1.6.0-rc.1", "После восстановления сервиса история дополнена до 13 задач. Результаты и ошибки прежней сборки приведены на следующей странице.")], [.37,.63], 9.9)
        top = paragraph_pair(c, top+20, "Что изменилось в выдаче",
                             "Скрипт готовит параметры встроенного Excel и сохраняет текст ответа. После записи он сравнивает фактический файл с расчётом, включая значения, типы ячеек, формулы, оформление, примечания, ссылки и паспорт трёх входов. При расхождении предусмотрена одна новая выдача из исходного шаблона.")
        top = paragraph_pair(c, top, "Как подтвердить результат на платформе",
                             "В новой задаче нужно приложить три исходные книги, оставить поле сообщения пустым и сохранить заключительный текст. Исход первого нажатия «Скачать» записывают до повтора. Полученную книгу отдельно проверяют по эталону и повторным расчётом.")
        link(c, M, top, "Протокол нативных запусков", f"{SOURCE}/docs/Прогон-GigaCowork.md")
        link(c, M+260, top, "Зафиксированное состояние", f"{SOURCE}/evidence/gigacowork/downloads.json")
        footer(c, "Нативная выдача Excel")
        return
    rows = []
    durations = []
    reviewed = {(item["dataset"], item["run"]): item for item in evidence["reply_checks"]}
    titles = dict(GROUPS)
    pending = evidence["missing_tasks"]
    def share(value, times):
        return f"{value} из {len(times)}" if times else "—"
    for group, name in GROUPS:
        series = sorted((r for r in observations["runs"] if r["dataset"] == group), key=lambda r: r["run"])
        if evidence["complete_series"] and not {1, 2, 3}.issubset(r["run"] for r in series):
            raise ValueError(f"{name}: не хватает наблюдений в интерфейсе.")
        times = [r["seconds"] for r in series]
        first = sum(reviewed[group, r["run"]]["first_card_download"] for r in series)
        automatic = sum(reviewed[group, r["run"]]["without_confirmation"] for r in series)
        durations.extend(times)
        timings = " · ".join(f"№{r['run']} {r['seconds']}" for r in series) or "—"
        rows.append((name, timings, share(sum(t <= 60 for t in times), times), share(first, times), share(automatic, times)))
    top = table(c, top, ["Набор", "Задача и время, с", "До 60 с", "С первой карточки", "Без подтверждений"], rows,
                [.18, .22, .14, .23, .23], 9.8)
    total = len(durations)
    planned = evidence["planned_tasks"]
    if total + len(pending) != planned:
        raise ValueError("Состав наблюдений не совпадает с планом серии.")
    open_tasks = ", ".join(f"{titles[r['dataset']]} №{r['run']}" for r in pending)
    status = (f"Зафиксированы все {total} ответов." if not pending
              else f"Зафиксировано {total} из {planned} ответов. Ожидаются {open_tasks}.")
    clicked = sum((item.get("download_attempts") or 0) > 0 for item in evidence["collection"])
    awaiting = sum((item.get("download_attempts") or 0) > 0 and item["first_click_downloaded"] is None
                   for item in evidence["collection"])
    waiting_note = f" Задач, в которых после первого нажатия получение файла ещё проверяется, — {awaiting}." if awaiting else ""
    top = paragraph_pair(c, top+16, "Файл и действия оператора",
                         f"{status} Первая карточка появилась в {aggregate['first_response_cards']} ответах. Число скачанных с неё книг — {aggregate['first_card_downloads']}. Первое нажатие дало файл в {aggregate['first_click_downloads']} из {clicked} задач с попыткой скачивания.{waiting_note} Медиана времени — {median(durations):g} с.")
    top = paragraph_pair(c, top, "Точное совпадение текста",
                         f"В {aggregate['exact_bodies_passed']} из {total} ответов каждый символ совпал с одной из шести формулировок. Точный текст и книгу с первой карточки без запроса разрешения получили в {aggregate['body_first_card_without_confirmation']} из {total} задач. При одновременном требовании первого клика и срока до минуты — в {aggregate['full_first_attempt_passed']} из {total}.")
    for r in runs:
        artifact = ROOT / "evidence/gigacowork" / r["file"]
        if sha256(artifact.read_bytes()).hexdigest() != r["sha256"]:
            raise ValueError(f"Контрольная сумма скачанного файла отличается: {artifact.name}")
    checked = sum(r["replay"]["checked_cells"] for r in runs)
    differences = sum(r["replay"]["difference_count"] for r in runs)
    minimum = min((r["score"]["minimum_field_accuracy"] for r in runs), default=None)
    invented = sum(r["score"]["invented"] for r in runs)
    verified = (f"Полностью прошли сверку {aggregate.get('workbooks_passed',len(runs))} из {len(runs)} скачанных книг. Совпали {aggregate['exact_rows_across_runs']} из {sum(r['score']['total'] for r in runs)} строк. Минимальная точность по полям — {minimum:.0%}, подстановок вместо пропусков — {invented}. Пересчёт охватил {decimal_ru(checked, 0)} ячеек с форматами, примечаниями и ссылками. Различий — {differences}."
                if runs else "На момент фиксации скачанные файлы отсутствуют. Независимая сверка Excel ожидается.")
    top = paragraph_pair(c, top, "Проверка скачанных файлов", verified)
    renamed = next((r for r in runs if r["dataset"] == "base" and r["run"] == 4), None)
    if renamed:
        original_digest = sha256((ROOT/"fixtures/Вход/Начисления.xlsx").read_bytes()).hexdigest()
        if not any(item["name"] == "Сверка.xlsx" and item["sha256"] == original_digest
                   for item in renamed["input_passport"].values()):
            raise ValueError("Исходные начисления контрольной задачи не подтверждены.")
        note = (f"В четвёртой базовой задаче исходные начисления назывались «Сверка.xlsx». "
                f"Паспорт подтвердил SHA-256 входа. В результате совпали {renamed['score']['exact']} из {renamed['score']['total']} строк.")
        direct = evidence.get("source_redownload")
        direct_series = ""
        if not direct and recovery_path.exists():
            direct = json.loads(recovery_path.read_bytes()).get("source_redownload")
            direct_series = " серии A"
        if direct:
            if direct["sha256"] != original_digest or not direct["matches_original_and_manifest"]:
                raise ValueError("Повторная загрузка исходных начислений не подтверждена.")
            note += f" После задачи{direct_series} исходник скачали отдельно. Размер в байтах — {decimal_ru(direct['size_bytes'], 0)}. И размер, и SHA-256 совпали с оригиналом."
    else:
        note = "Для четвёртой базовой задачи входные начисления переименовали в «Сверка.xlsx». Получение скачанной книги с подтверждённым паспортом в этой задаче остаётся открытым."
    top = paragraph_pair(c, top, "Если вход называется «Сверка.xlsx»", note)
    link(c, M, top, "Протокол нативных запусков", f"{SOURCE}/docs/Прогон-GigaCowork.md")
    link(c, M+260, top, "Проверка скачанных XLSX", f"{SOURCE}/evidence/gigacowork/downloads.json")
    footer(c, "Нативная выдача Excel")


def compare_native(c, preview=False):
    recovery_path = ROOT / "evidence/gigacowork-recovery/downloads.json"
    has_recovery = recovery_path.exists()
    intro = ("RC1 — предыдущий архив. A и B — две самостоятельные серии одного нового архива. "
             "До старта B закрепили все 13 задач. " if has_recovery else "")
    top = page(c, "Измерения  /  два выпуска", "Сравнение в GigaCowork",
               intro + "В каждой серии четыре базовые задачи и по три на остальных наборах. Входы и критерии одни и те же.")
    previous_path = "evidence/gigacowork-rc1-complete/downloads.json"
    current_path = "evidence/gigacowork/downloads.json"
    if preview and not (ROOT / previous_path).exists():
        paragraph_pair(c, top, "Предварительная вёрстка", "Сопоставление заполняется после записи обеих серий.")
        footer(c, "Сопоставление выпусков")
        return
    old, new = read(previous_path), read(current_path)
    release_sha = sha256((ROOT/"submission/01-agent.zip").read_bytes()).hexdigest()
    if old["agent_zip_sha256"] != RC_ARCHIVE or new["agent_zip_sha256"] != release_sha or release_sha == RC_ARCHIVE:
        raise ValueError("Для сравнения нужны зафиксированные наблюдения двух разных архивов.")
    def timeline(series):
        clicks = {(r["dataset"],r["run"]): r for r in series["collection"]}
        return clicks, [r["ui_seconds"] for r in series["reply_checks"]]
    original, times_old = timeline(old)
    if not old["complete_series"] or len(times_old) != 13 or old["expected_tasks"] != new["expected_tasks"]:
        raise ValueError("Планы двух серий различаются.")
    if any(original[key]["first_click_downloaded"] is not False for key in (("base", 1), ("winter", 1))):
        raise ValueError("Документированные исходы двух первых кликов кандидата расходятся с историей.")
    series = [old, new]
    headers = ["Наблюдаемый результат", "1.6.0-rc.1", TAG[1:]]
    widths = [.57, .215, .215]
    if has_recovery:
        recovery = json.loads(recovery_path.read_bytes())
        plan = ROOT / "evidence/gigacowork/plan.json"
        if not plan.exists() or sha256(plan.read_bytes()).hexdigest() != SERIES_B_PLAN:
            raise ValueError("Отсутствует зафиксированный до запусков план серии B.")
        files_a = {r["attachment_card"] for r in read("evidence/gigacowork-recovery/replies.json")["runs"]}
        files_b = {r["attachment_card"] for r in read("evidence/gigacowork/replies.json")["runs"]}
        if (files_a & files_b) - {None}:
            raise ValueError("Одна и та же карточка включена в две серии нового архива.")
        if (recovery["agent_zip_sha256"] != release_sha or recovery["expected_tasks"] != new["expected_tasks"]
                or not recovery["complete_series"] or len(recovery["runs"]) != 13):
            raise ValueError("Серия A не соответствует зафиксированному плану и архиву серии B.")
        series = [old, recovery, new]
        headers = ["Наблюдаемый результат", "1.6.0-rc.1", "Серия A", "Серия B"]
        widths = [.54, .16, .15, .15]
    rows = []
    for label, key in (
            ("Ответ совпал посимвольно", "exact_bodies_passed"),
            ("Карточка появилась в первом ответе", "first_response_cards"),
            ("Файл получен с первого нажатия", "first_click_downloads"),
            ("Не потребовалось разрешение оператора", "no_confirmations"),
            ("До 60 секунд по интерфейсу", "ui_within_60_seconds"),
            ("Физически получены книги", "workbooks"),
            ("Книга полностью прошла независимую сверку", "workbooks_passed"),
            ("Все условия вместе, включая верную книгу", "full_first_attempt_passed")):
        rows.append([label, *[f"{s['aggregate'][key]} / {len(s['reply_checks'])}" if s["reply_checks"] else "—" for s in series]])
    durations = [[r["ui_seconds"] for r in s["reply_checks"]] for s in series]
    rows.append(["Медиана времени по интерфейсу", *[f"{median(times):g} с" if times else "—" for times in durations]])
    top = table(c, top, headers, rows, widths, 9.4)
    if has_recovery:
        total = sum(len(s["reply_checks"]) for s in series[1:])
        first = sum(s["aggregate"]["first_click_downloads"] for s in series[1:])
        passed = sum(s["aggregate"]["workbooks_passed"] for s in series[1:])
        top = paragraph_pair(c, top+12, "Обе серии нового архива",
                             f"В A для базовой, месячной и зимней задач №2 понадобилось второе нажатие «Скачать». В A и B вместе с первого нажатия получено {first} из {total} книг. Независимую проверку прошли {passed} из {total}.")
        top -= 8
    top = paragraph_pair(c, top+12, "Что показала проверка предрелиза",
                         "У базовой №1 и зимней №1 первое нажатие «Скачать» не дало файла. После восстановления в «Магазины» №2 обнаружили 24 текстовых даты вместо дат Excel, а в «Зима» №2 отсутствовал заголовок A1 «ID магазина». Ошибки скачивания и ошибки книги учитываются раздельно.")
    timing = read("evidence/native-local-timing.json")
    previous, candidate = [timing["summary"][p]["median_seconds"] for p in ("previous","candidate")]
    top = paragraph_pair(c, top, "Сколько времени заняла проверка",
                         f"В 16 парных измерениях число вызовов Python сократилось с трёх до двух. Медиана подготовки — {decimal_ru(previous['prepare'],3)} и {decimal_ru(candidate['prepare'],3)} с. Медиана полного пути с проверкой выданного файла — {decimal_ru(previous['workflow'],3)} и {decimal_ru(candidate['workflow'],3)} с. Здесь Excel имитировался локально.")
    link(c, M, top, "Сопоставление задач по номерам", f"{SOURCE}/docs/Прогон-GigaCowork.md")
    link(c, M+260, top, "Исходный срез предрелиза", f"{URL}/blob/v1.6.0-rc.1/evidence/gigacowork/downloads.json")
    footer(c, "Сопоставление выпусков")


def rescoring(c):
    top = page(c, "Измерения  /  повторная оценка", "Что проверяет валидатор",
               "Модель выбирает два действия сотрудника. Скрипт составляет ответ с числами и примерами из журнала. В GigaCowork файл выдаёт отдельная карточка. Это позволяет сверить весь текст сообщения с тем, что вернул скрипт.")
    report = read("evidence/reply-review.json")
    records = report["original_runs"]
    distinct = len({r["reply_sha256"] for r in records})
    qa = report["controlled_edits"]
    factual_edits = ("attachment", "deviation_example", "registry_example")
    wording_edits = ("invented_conclusion", "merged_paragraphs", "case_substitution")
    def detection(keys, field):
        return f"{sum(qa[key][field] for key in keys)} из {sum(qa[key]['total'] for key in keys)}"
    top = table(c, top, ["Что проверяется", "Примеры и ссылка", "Весь текст"], [
        ("Приняты архивные ответы", f"{sum(not r['additional_errors'] for r in records)} из {len(records)}",
         f"{sum(r['exact_body']['passed'] for r in records)} из {len(records)}"),
        ("Найдена подмена ссылки, суммы или номера документа", detection(factual_edits, "caught_extended"), detection(factual_edits, "caught_exact")),
        ("Найдены дописанный вывод, слитые абзацы или смена регистра", detection(wording_edits, "caught_extended"), detection(wording_edits, "caught_exact"))],
        [.48, .26, .26], 10)
    caught = sum(block["caught_exact"] for block in qa.values())
    edits = sum(block["total"] for block in qa.values())
    top = paragraph_pair(c, top+22, "Один дефект на копию",
                         f"В эксперименте {len(records)} исходных ответов и {distinct} различных текстов. Сделали шесть копий каждого ответа. В каждую внесли одно изменение из перечисленных в таблице. Проверка полного текста обнаружила {caught} из {edits} подмен.")
    top = paragraph_pair(c, top, "Как перепроверить результат",
                         "Утилита review_replies.py проверяет адрес книги, значение в примере отклонения и документ реестра. Посимвольный контроль сравнивает каждый ответ с одной из шести версий, составленных по независимому эталону. Для повторной оценки достаточно сохранённых журналов.")
    link(c, M, top, "Протокол переоценки", f"{SOURCE}/evidence/reply-review.json")
    top += 45
    rule(c, M, top, WIDTH)
    history = read("evidence/reply-baseline-v1.5.json")
    top = paragraph_pair(c, top+13, "Что показала переоценка версии 1.5",
                         f"Смысловую проверку прежней версии прошли 12 из 13 ответов GigaCowork. При сравнении сохранённых текстов с форматом карточки 1.6 дословно совпал {history['as_recorded']} из {history['total']}. Если разрешить прежний последний абзац «Сверка.xlsx», совпадений {history['with_legacy_filename_allowed']} из {history['total']}.")
    link(c, M, top, "Переоценка записей предыдущей версии", f"{SOURCE}/evidence/reply-baseline-v1.5.json")
    footer(c, "Проверка сохранённого текста")


def robustness(c):
    top = page(c, "Измерения  /  устойчивость", "Пороги и форма выгрузки",
               "На синтетических счетах проверили влияние порогов, перестановку колонок и время обработки больших выгрузок.")
    thresholds = read("evidence/threshold-study.json")
    diagonal = [sum(dataset["exceeded"] for dataset in profile["datasets"].values())
                for profile in thresholds["profiles"] if profile["energy_pct"] == profile["money_pct"]]
    top = table(c, top, ["Порог энергии и суммы", "5% и 5%", "10% и 10%", "20% и 20%"],
                [("Документов с превышением", *diagonal)], [.46, .18, .18, .18], 10)
    profiles = len(thresholds["profiles"])
    top = paragraph_pair(c, top+18, "Чувствительность к параметрам",
                         f"Оба порога меняли независимо. Сочетаний — {profiles}, наборов — {len(thresholds['input_sha256'])}. Выполнено {thresholds['workbook_runs']} расчётов и {thresholds['row_checks']} проверок строк. Повышение обоих порогов с 10% до 20% уменьшило число сигналов с {diagonal[1]} до {diagonal[2]} на тех же {thresholds['row_checks'] // profiles} начислениях.")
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
    top = table(c, top, ["Кому и зачем", "Вопрос и допущение до ответа"], [
        ("Руководителю направления · нагрузка на ручную проверку", "Какие пороги использовать? Для энергии и суммы без НДС действуют отдельные пороги. Флаг возникает при отклонении более чем на 10% вверх."),
        ("Специалисту по нормативам · выбор версии", "Как применять внутримесячные редакции и конфликтующие планы? Берём норму на первое число. Если база неоднозначна, запрашиваем уточнение."),
        ("Супервайзеру · неполный период", "Когда можно пересчитать норматив по числу дней? До согласования неполный месяц и перерасчёт передаём сотруднику."),
        ("Владельцу справочника · привязка прибора", "Какие ID эквивалентны и когда меняли счётчики? Действует одна пара реквизитов на магазин. Ведущие нули номера счётчика значимы."),
        ("Сотруднику проверки · полнота месяца", "Как подтвердить полный комплект счетов? Складываем приложенные самостоятельные документы. При конфликте копий помечаем итог как предварительный."),
        ("Руководителю пилота · трудозатраты", "Кто закрывает флаг и какой выигрыш по времени нужен? Сравниваем ручную и автоматизированную проверку сопоставимых пачек. Цель согласуем до пилота.")], [.32, .68], 9.2)
    top = paragraph_pair(c, top+18, "Как принять решение",
                         "Запустите каждый набор трижды. Пороги БТ — точность расчёта от 95%, правильная форма книги во всех запусках, ноль подставленных значений и одинаковые решения в повторах. Ориентир времени — до минуты, если позволяет инфраструктура.")
    top = paragraph_pair(c, top, "История v1.5.0 · выдача первой карточки",
                         "В предыдущем выпуске из 13 задач сразу скачались 12 книг. В первой месячной задаче платформа запросила подтверждение перезаписи, а для получения результата понадобилось новое сообщение. В версии 1.6 каждая выдаваемая книга получает своё имя.")
    top = text(c, M, top-3, "Итоговую приёмку и экономию времени на реальных документах подтверждает заказчик в своём пространстве.", color=MUTED) + 10
    link(c, M, top, "Скачать комплект поставки", f"{URL}/releases/tag/{TAG}")
    link(c, M+240, top, "Протокол личного пространства v1.5", f"{HISTORY}/docs/Прогон-GigaCowork.md")
    footer(c, "Проверка у заказчика")


def motivation(c):
    top = page(c, "Участие в команде", "Почему я выбираю этот проект",
               "Направление проектной деятельности — AI Engineering.")
    parts = read("docs/мотивация.json")
    for title, body in parts[:2]:
        label(c, M, top, title.upper())
        top = text(c, M, top+23, body, 13.2, "Serif", INK, WIDTH-6, 19.2) + 26
        rule(c, M, top-12, WIDTH)
    label(c, M+15, top+13, parts[2][0].upper())
    text(c, M+15, top+39, parts[2][1], 12.6, "Serif", INK, WIDTH-30, 18)
    footer(c, "Мотивация")


def attach_run_log(c):
    """Вкладывает исходные байты контрольного прогона для проверки PDF без сети."""
    data = (ROOT / "evidence/gigachat/winter/run-1/run.json").read_bytes()
    name = PDFString("gigachat-winter-run-1.json")
    stream = PDFStream(PDFDictionary({"Type": PDFName("EmbeddedFile")}), data)
    spec = PDFDictionary({"Type": PDFName("Filespec"), "F": name,
                          "EF": PDFDictionary({"F": c._doc.Reference(stream)})})
    names = PDFArray([name, c._doc.Reference(spec)])
    c._doc.Catalog.Names = PDFDictionary({"EmbeddedFiles": PDFDictionary({"Names": names})})


def build(path, preview=False):
    fonts()
    evidence = read("evidence/reply-review.json")
    if not preview and (not evidence["passed"] or evidence["agent_zip_sha256"] != sha256((ROOT/"submission/01-agent.zip").read_bytes()).hexdigest()):
        raise ValueError("Переоценка относится к другому архиву или содержит ошибки.")
    path.parent.mkdir(parents=True, exist_ok=True)
    c = Canvas(str(path), pagesize=A4, invariant=1, pageCompression=1)
    c.setTitle("Сверка начислений за электроэнергию")
    c.setAuthor("Decakeee")
    c.setSubject("Алгоритм, контрольные прогоны и условия приёмки в GigaCowork")
    for section in (cover, rules, workbook, winter, live, native, compare_native, rescoring, robustness, pilot, motivation):
        if section in (live, native, compare_native):
            section(c, preview)
        else:
            section(c)
    attach_run_log(c)
    c.save()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, default=ROOT/"submission/03-report.pdf")
    parser.add_argument("--preview", action="store_true", help="Проверить вёрстку до появления новых протоколов")
    args = parser.parse_args()
    if args.preview and args.out.resolve() == (ROOT/"submission/03-report.pdf").resolve():
        parser.error("Предварительному отчёту укажите отдельный путь через --out.")
    build(args.out, args.preview)
