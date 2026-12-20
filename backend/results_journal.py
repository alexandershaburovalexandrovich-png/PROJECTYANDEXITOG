# -*- coding: utf-8 -*-
"""Журнал итоговых результатов: data/results_journal.xlsx (листы = группы).

Колонки (A..K — прежние): Зачетка | Дата проверки | Код (25) | Оформление (15) |
Вычисления (40) | Сводная таблица (10) | Вопросы (10) | Бонус | Штраф | Итоговый балл | Оценка.
Добавлены: L «Попыток (макс 3)», M «Средний балл по попыткам (округл. вверх)».

Средний балл: среднее оценок попыток (из store.attempt_scores, 0..100) с округлением ВВЕРХ
(math.ceil). Обновляется при каждой принятой сдаче (best-effort, не ломает приём)."""
import os
import math
import threading

import openpyxl

from . import standards

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RJ_FILE = os.path.join(ROOT, "data", "results_journal.xlsx")
GROUPS_FILE = os.path.join(ROOT, "data", "groups.xlsx")

HEADER = ["Номер зачётки", "Дата проверки", "Код (25)", "Оформление (15)", "Вычисления (40)",
          "Сводная таблица (10)", "Вопросы (10)", "Бонус", "Штраф", "Итоговый балл", "Оценка",
          "Попыток (макс 3)", "Средний балл по попыткам (округл. вверх)"]
FIRST_ROW = 2
_LOCK = threading.Lock()

GRADE = [(90, "отлично"), (75, "хорошо"), (60, "удовлетворительно")]


def _resolve(p):
    return p if os.path.isabs(p) else os.path.join(ROOT, p)


def _sheet_names(groups_path=None):
    gp = groups_path or GROUPS_FILE
    try:
        wb = openpyxl.load_workbook(gp, read_only=True, data_only=True)
        names = [ws.title for ws in wb.worksheets if ws.title]
        wb.close()
        return names
    except Exception:
        return ["ПИ-01", "ПИ-02", "ПИ-03"]


def ensure_file(groups_path=None, rj_path=None):
    rp = rj_path or RJ_FILE
    os.makedirs(os.path.dirname(rp) or ".", exist_ok=True)
    wb = None
    if os.path.exists(rp):
        wb = openpyxl.load_workbook(rp)
    else:
        wb = openpyxl.Workbook()
    if wb is None:
        return rp
    try:
        for name in _sheet_names(groups_path):
            if name in wb.sheetnames:
                ws = wb[name]
            else:
                ws = wb.create_sheet(name)
            for j, h in enumerate(HEADER, start=1):
                if ws.cell(row=1, column=j).value != h:
                    ws.cell(row=1, column=j, value=h)
            if ws.max_row < 1:
                ws.delete_rows(1, 1) if False else None
        # удаляем лишние пустые листы-шаблоны (кроме первого), если не совпадают с группами
        wb.save(rp)
        return rp
    finally:
        try:
            wb.close()
        except Exception:
            pass


def _rows(ws):
    rows = []
    for row in ws.iter_rows(min_row=FIRST_ROW, max_col=len(HEADER), values_only=True):
        a = row[0]
        if a is None or not str(a).strip():
            break
        rows.append([row[i] if i < len(row) else None for i in range(len(HEADER))])
    return rows


def _write(ws, rows):
    for i, r in enumerate(rows):
        rr = FIRST_ROW + i
        for j in range(len(HEADER)):
            ws.cell(row=rr, column=j + 1, value=r[j])
    last = FIRST_ROW + len(rows)
    if ws.max_row > last:
        ws.delete_rows(last + 1, ws.max_row - last)


def _norm(v):
    from .norm import norm
    return norm(str(v or ""))


def upsert(group, ident, fio_short="", date_str="", attempts=None, avg_ceil=None,
           q_earned=None, penalty=None, final=None, rj_path=None):
    rp = rj_path or RJ_FILE
    ensure_file(rj_path=rp)
    with _LOCK:
        wb = openpyxl.load_workbook(rp)
        if group in wb.sheetnames:
            ws = wb[group]
        else:
            ws = wb.create_sheet(group)
            for j, h in enumerate(HEADER, start=1):
                ws.cell(row=1, column=j, value=h)
        rows = _rows(ws)
        ident_n = _norm(ident)
        idx = next((i for i, r in enumerate(rows) if _norm(r[0]) == ident_n), None)
        score100 = int(final or 0)
        pct = score100 / (standards.RESULT_MAX_TOTAL or 1) * 100 if final else 0.0
        grade = next((g for th, g in GRADE if pct >= th), "не зачтено")
        row = [str(ident).strip(), date_str, "", "", "", "", int(q_earned or 0),
               "", int(penalty or 0), int(final or 0), grade,
               min(3, int(attempts or 0)), int(avg_ceil) if avg_ceil is not None else ""]
        if idx is None:
            rows.append(row)
        else:
            keep = rows[idx]
            row[2] = keep[2] or ""   # Код etc. заполняет преподаватель вручную — не затираем
            row[3] = keep[3] or ""
            row[4] = keep[4] or ""
            row[5] = keep[5] or ""
            row[7] = keep[7] or ""
            rows[idx] = row
        _write(ws, rows)
        wb.save(rp)
        return True