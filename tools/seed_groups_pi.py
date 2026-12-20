# -*- coding: utf-8 -*-
"""Пересоздаёт data/groups.xlsx: листы ПИ-01/02/03, шапка:
  A «Номер зачетки» | B «ФамилияИО» | C «Дата сдачи» | D «Статус»
demo-строки: A = номер зачётки, B = краткое ФИО (в реальном потоке B/C/D заполняются
при приёме работы: insert_or_update(ident, short_fio, group, date, status)).
Самопроверка на временной копии: вставка номеров в обратном порядке => лист отсортирован.
"""
import os
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

import openpyxl

DATA = os.path.join(ROOT, "data")
os.makedirs(DATA, exist_ok=True)
PATH = os.path.join(DATA, "groups.xlsx")

DEMO = {"ПИ-01": [("РИ-100001", "Иванов И.И.")],
        "ПИ-02": [("РИ-200001", "Петров П.П.")],
        "ПИ-03": [("РИ-300001", "Сидорова А.С.")]}

wb = openpyxl.Workbook()
for i, name in enumerate(["ПИ-01", "ПИ-02", "ПИ-03"]):
    ws = wb.active if i == 0 else wb.create_sheet(name)
    ws.title = name
    ws.cell(row=1, column=1, value="Номер зачетки")
    ws.cell(row=1, column=2, value="ФамилияИО")
    ws.cell(row=1, column=3, value="Дата сдачи")
    ws.cell(row=1, column=4, value="Статус")
    for n, (ident, short) in enumerate(DEMO[name], start=2):
        ws.cell(row=n, column=1, value=ident)
        ws.cell(row=n, column=2, value=short)
wb.save(PATH)
print("saved", PATH)

from backend.groups import GroupDir
from backend.norm import norm

tmp = tempfile.mkdtemp()
tp = os.path.join(tmp, "g.xlsx")
wb2 = openpyxl.Workbook()
ws = wb2.active
ws.title = "ПИ-01"
ws.cell(row=1, column=1, value="Номер зачетки")
ws.cell(row=1, column=2, value="ФамилияИО")
ws.cell(row=1, column=3, value="Дата сдачи")
ws.cell(row=1, column=4, value="Статус")
wb2.save(tp)

g = GroupDir(tp)
g.insert_or_update("РИ-100099", "Сидоров С.С.", "ПИ-01", "12.12.2026", "сдал")
g.insert_or_update("РИ-100001", "Андреев А.А.", "ПИ-01", "12.12.2026", "сдал")
g.insert_or_update("РИ-100050", "Борисов Б.Б.", "ПИ-01", "12.12.2026", "сдал")

wb3 = openpyxl.load_workbook(tp, read_only=True, data_only=True)
ws3 = wb3["ПИ-01"]
vals_a = [ws3.cell(row=r, column=1).value for r in range(2, ws3.max_row + 1)]
vals_b = [ws3.cell(row=r, column=2).value for r in range(2, ws3.max_row + 1)]
norms_b = [norm(str(v)) for v in vals_b]
order_ok = all(norms_b[i] <= norms_b[i + 1] for i in range(len(norms_b) - 1))
print("A:", vals_a)
print("B:", vals_b)
print("B-alphabetical order:", order_ok)
assert order_ok, "B nie отсортирован: %s" % vals_b
assert "Борисов Б.Б." in vals_b and "Сидоров С.С." in vals_b
print("SELF-TEST OK")