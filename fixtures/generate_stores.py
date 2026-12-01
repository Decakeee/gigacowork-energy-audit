"""Второй контроль: независимые входные таблицы и ручная разметка документов.

Ожидаемые базы, дельты и вердикты в ORACLE записаны отдельно от месячного
справочника и фактов. Из общего генератора используется только оформление XLSX и заголовки.
"""
import argparse
import calendar
from datetime import date
from pathlib import Path
from generate import CHARGES, NORMS, STORES, DETAIL, REG, LOG, workbook

# Апрель, май и июнь. Строки с одинаковым фактом у разных магазинов должны дать разные статусы.
PLANS = [(1000,1200,1100), (2000,1800,2200), (500,550,650), (1500,1600,1700),
         (800,900,1000), (1100,1300,1400), (2500,2600,2800), (3000,3100,None)]
FACTS = [(1500,7500), (1500,7500), (550,2750), (1500,8250.75), ("1 00 0",4000), (-15,-75),
         (2500,"12 50 0"), (3000,15000), ("1\u202f200,50","6\u00a0000,00"), (1980,9900),
         (630,3150), (1600,8000), (891,4954.5), (1300,6500), (2470,12350), ("1 2",15500),
         (1100,5500), (2422,11000), (650,3250), (1870,9350), (950,4750), (1400,7000),
         (2800,14000), (3000,15000)]
ORDER = [2,13,9,21,1,7,18,3,20,16,6,24,4,10,23,5,8,17,14,22,12,11,15,19,25]
O, X, Q = "В норме", "Превышение", "Требуется уточнение"
# ID, месяц, факт кВт·ч и руб., статус, две базы, версия, две пары отклонений.
ORACLE = {
  1: (1,4,1500,7500,X,1000,5000,"A",500,.5,2500,.5),
  2: (2,4,1500,7500,O,2000,10000,"A",-500,-.25,-2500,-.25),
  3: (3,4,550,2750,O,500,2500,"A",50,.1,250,.1),
  4: (4,4,1500,8250.75,X,1500,7500,"A",0,0,750.75,.1001),
  5: (5,4,None,4000,"bad_qty"), 6:(6,4,-15,-75,"adjust"),
  7: (7,4,2500,None,"bad_net"), 8:(8,4,3000,15000,"partial"),
  9: (1,5,1200.5,6000,O,1200,6000,"A",.5,1/2400,0,0),
  10:(2,5,1980,9900,O,1800,9000,"A",180,.1,900,.1),
  11:(3,5,630,3150,O,600,3000,"B",30,.05,150,.05),
  12:(4,5,None,8000,"unit"),
  13:(5,5,891,4954.5,X,900,4500,"A",-9,-.01,454.5,.101),
  14:(6,5,1300,6500,O,1300,6500,"A",0,0,0,0),
  15:(7,5,2470,12350,O,2600,13000,"A",-130,-.05,-650,-.05),
  16:(8,5,None,15500,"bad_qty"),
  17:(1,6,1100,5500,O,1100,5500,"A",0,0,0,0),
  18:(2,6,2422,11000,X,2200,11000,"A",222,111/1100,0,0),
  19:(3,6,650,3250,O,650,3250,"A",0,0,0,0),
  20:(4,6,1870,9350,O,1700,8500,"A",170,.1,850,.1),
  21:(5,6,950,4750,O,1000,5000,"A",-50,-.05,-250,-.05),
  22:(99,6,1400,7000,"unknown"), 23:(7,None,2800,14000,"month"),
  24:(8,6,3000,15000,"norm"), 25:(1,4,1500,7500,"dup"),
}
ISSUE = {
    "bad_qty": (1,Q,"Некорректное поле: потребление","Проверить исходную выгрузку."),
    "adjust": (4,"Исключение: перерасчёт","Корректировка ранее начисленного периода","Сверить с исходным документом."),
    "bad_net": (8,Q,"Некорректная сумма без НДС или потребление","Проверить исходные числовые поля."),
    "partial": (5,"Исключение: неполный месяц","Даты покрывают часть календарного месяца","Проверить дни начисления."),
    "unit": (7,Q,"Несовпадение или неизвестность единиц","Проверить единицы энергии в обеих выгрузках."),
    "unknown": (2,Q,"Магазин не найден","Сверить ID со справочником магазинов."),
    "month": (1,Q,"Нет поля: период","Проверить исходную выгрузку."),
    "norm": (6,Q,"Нет норматива","Запросить действующий норматив на этот месяц."),
    "dup": (3,"Исключение: дубль","Дубль исходной строки 6","Проверить повтор документа."),
}


def month_start(month):
    return date(2025, month, 1)


def generate(folder):
    stores = [[f"М-{i:02}", "Маркет «"+name+"»", f"00{i}45", f"С-{i}", 80+10*i, "08–20", "работает"]
              for i,name in enumerate(("Ива","Поле","Клён","Озеро","Луч","Сад","Утро","Юг"),1)]
    norms = []
    for i, quarters in enumerate(PLANS,1):
        for month, base in enumerate(quarters,4):
            if base is not None:
                norms.append([f"м_{i}",month_start(month),base,"кВт·ч",base*5,"A",month_start(3),"Месячный план точки"])
    for base,version,since in [(600,"B",month_start(5)),(730,"C",date(2025,5,2))]:
        norms.append(["м_3",month_start(5),base,"кВт·ч",base*5,version,since,"Уточнение плана"])
    charges, answers, register, ledger = [], [], [], []
    for line, case in enumerate(ORDER,2):
        index = 1 if case == 25 else case
        point, month = (index-1)%8+1, 4+(index-1)//8
        qty, money = FACTS[index-1]
        doc = f"К-{index:02}"
        account_id = "М-99" if index == 22 else f"М-{point:02}"
        if index == 9:
            account_id = " м_0001 "
        start = month_start(month)
        last = calendar.monthrange(2025,month)[1]
        # При неправильной net-сумме исходный источник не даёт и производные налоговые поля.
        net = 6000 if index == 9 else money
        vat = round(net*.2, 2) if isinstance(net,(float,int)) else None
        charges.append([account_id,f"00{point}45",f"С-{point}",None if index==23 else start,
                        date(2025,month,2) if index==8 else start,date(2025,month,last),doc,
                        "перерасчёт" if index==6 else "основное",qty,"кВт" if index==12 else "кВт·ч",
                        None,money,vat,round(net+vat,2) if vat is not None else None])

        point, month, qty, net, tag, *calculated = ORACLE[case]
        store_id, period = f"М-{point:02}", month_start(month) if month else None
        if tag in (O,X):
            rule, status = 8, tag
            reason = f"Энергия {qty} / {calculated[0]} кВт·ч, сумма {net} / {calculated[1]} руб. без НДС. Пороги 10% и 10%."
        else:
            rule, status, reason, action = ISSUE[tag]
            calculated = [None]*7
            register.append([line,store_id,period,doc,status,reason,action])
        answers.append([store_id,period,qty,net,*calculated,status,reason])
        ledger.append([line,doc,store_id,period,rule,status,reason])
    for file,title,headers,rows in [("Операции","Ведомость",CHARGES,charges),("Планы","Сезоны",NORMS,norms[::-1]),
                                    ("Точки","Филиалы",STORES,stores[::-1])]:
        columns = list(range(2,len(headers))) + [1,0]
        workbook(folder/"Вход"/(file+".xlsx"), [(title,[headers[i] for i in columns],
                                                 [[r[i] for i in columns] for r in rows])])
    workbook(folder/"Эталон.xlsx",[("Отклонения",DETAIL,answers),("Реестр исключений",REG,register),
                                   ("Журнал решений",LOG,ledger)])


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out",type=Path,default=Path(__file__).parent/"Магазины")
    generate(parser.parse_args().out)
