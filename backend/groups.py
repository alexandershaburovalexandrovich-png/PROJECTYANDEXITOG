# -*- coding: utf-8 -*-
"""Справочник групп: data/groups.xlsx. Лист = группа.

Столбцы: A — «Номер зачетки» (идентификатор: РИ-ХХХХХХ либо ФИО — режи KEY_MODE),
         B — «ФамилияИО» (короткая запись: фамилия + инициалы),
         C — «Дата сдачи», D — «Статус» («сдал»).
Чтение: только A (поиск по norm() во всех листах -> (лист, позиция в списке)).
Запись: insert_or_update(...) — сортирует лист по norm(B) («ФамилияИО»); при совпадении A
    обновляет B/C/D; после записи лист пересобирается отсортированным — инвариант порядка по B гарантирован.
    Поиск/идентичность — по столбцу A (номер зачётки). Ключ журнала — group:A (не ФИО, не номер в списке).
"""
import os
import threading

import openpyxl

from . import standards
from .norm import norm

_NOT_FIO_FIRST = ("фио", "фамилия", "студент", "имя", "№", "n/n", "п/п", "дата", "статус",
                  "номер", "зачетки", "зачётки", "фамилияио")

DEMO_SHEETS = ["ПИ-01", "ПИ-02", "ПИ-03"]
COL_A, COL_B, COL_C, COL_D = 1, 2, 3, 4
HEADER_A, HEADER_B, HEADER_C, HEADER_D = "Номер зачетки", "Студент", "Дата сдачи", "Статус"
HEADER_ROW = 1
FIRST_DATA_ROW = 2


def _looks_header(value) -> bool:
    """Шапка = ТОЧНОЕ совпадение слова-заголовка (не «одно слово вообще» —
    иначе «РИ-123456» без пробела ошибочно считался бы шапкой)."""
    if value is None:
        return True
    s = norm(str(value))
    if not s:
        return True
    return s in _NOT_FIO_FIRST or s.split()[0] in _NOT_FIO_FIRST


def ensure_seed(path):
    """Если файла нет — создаём листы DEMO_SHEETS с шапкой, без строк данных."""
    if os.path.exists(path):
        return False
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    wb = openpyxl.Workbook()
    for i, name in enumerate(DEMO_SHEETS):
        ws = wb.active if i == 0 else wb.create_sheet(name)
        ws.title = name
        ws.cell(row=HEADER_ROW, column=COL_A, value=HEADER_A)
        ws.cell(row=HEADER_ROW, column=COL_B, value=HEADER_B)
        ws.cell(row=HEADER_ROW, column=COL_C, value=HEADER_C)
        ws.cell(row=HEADER_ROW, column=COL_D, value=HEADER_D)
    wb.save(path)
    return True


def _raw_rows(ws):
    rows = []
    skip_next = True
    for row in ws.iter_rows(min_row=FIRST_DATA_ROW, max_col=COL_D, values_only=True):
        a = row[0] if len(row) > 0 else None
        if a is None:
            break
        s = norm(str(a))
        if not s:
            break
        if skip_next and _looks_header(a):
            skip_next = False
            continue
        skip_next = False
        b = row[1] if len(row) > 1 else None
        c = row[2] if len(row) > 2 else None
        d = row[3] if len(row) > 3 else None
        rows.append((s, str(a), str(b) if b is not None else "", str(c) if c is not None else "", str(d) if d is not None else ""))
    return rows


def _sort_key(row, index):
    """Ключ сортировки листа: norm(короткого ФИО из B); если B пуст — norm(A); ничья — индекс (стабильно)."""
    short = norm(row[2] or row[1] or "")
    return (short, index)


def ensure_sorted(ws, rows):
    ordered = sorted(rows, key=lambda r: _sort_key(r, rows.index(r)))
    for i, (_, raw, short, datev, statusv) in enumerate(ordered):
        r = FIRST_DATA_ROW + i
        ws.cell(row=r, column=COL_A, value=raw)
        ws.cell(row=r, column=COL_B, value=short or None)
        ws.cell(row=r, column=COL_C, value=datev or None)
        ws.cell(row=r, column=COL_D, value=statusv or None)
    last_row = FIRST_DATA_ROW + len(ordered)
    if ws.max_row > last_row:
        ws.delete_rows(last_row + 1, ws.max_row - last_row)
    return ordered != rows


class GroupDir:
    def __init__(self, path=None):
        self.path = path or standards.GROUPS_FILE
        try:
            ensure_seed(self.path)
        except Exception:
            pass
        self._lock = threading.Lock()
        self._mtime = None
        self._lists = {}
        self._names = {}

    def _read(self):
        lists, names = {}, {}
        if not os.path.exists(self.path):
            raise FileNotFoundError(f"Справочник групп не найден: {self.path}")
        wb = openpyxl.load_workbook(self.path, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                key = norm(ws.title)
                if not key:
                    continue
                names[key] = ws.title
                rows = []
                for row in ws.iter_rows(min_row=FIRST_DATA_ROW, max_col=COL_A, values_only=True):
                    v = row[0] if row else None
                    if v is None:
                        break
                    s = norm(str(v))
                    if not s:
                        continue
                    rows.append(s)
                lists[key] = [r for r in rows if r]
        finally:
            wb.close()
        return lists, names

    def _reload_if_changed(self):
        try:
            mtime = os.path.getmtime(self.path)
        except OSError:
            mtime = None
        with self._lock:
            if mtime != self._mtime:
                self._lists, self._names = self._read()
                self._mtime = mtime

    def _lists_snapshot(self):
        self._reload_if_changed()
        with self._lock:
            return dict(self._lists), dict(self._names)

    def find(self, ident, group_hint=""):
        ident_n = norm(ident)
        if not ident_n:
            return "not_found", None, None
        lists, names = self._lists_snapshot()
        hint_n = norm(group_hint)
        ordered = list(lists.keys())
        if hint_n and hint_n in lists:
            ordered = [hint_n] + [k for k in ordered if k != hint_n]
        hits = [k for k in ordered if ident_n in lists[k]]
        if not hits:
            return "not_found", None, None
        if len(hits) == 1:
            return "found", names[hits[0]], lists[hits[0]].index(ident_n) + 1
        if hint_n and hint_n in hits:
            return "found", names[hint_n], lists[hint_n].index(ident_n) + 1
        return "ambiguous", [names[k] for k in hits], None

    def group_of(self, ident, group_hint=""):
        status, sheet, number = self.find(ident, group_hint)
        if status == "found":
            return {"status": "found", "group": sheet, "number": number, "key": f"{sheet}:{norm(ident)}"}
        if status == "ambiguous":
            return {"status": "ambiguous", "groups": sheet, "key": None}
        return {"status": "not_found", "group": None, "number": None, "key": None}

    def sheet_row_count(self, sheet):
        try:
            wb = openpyxl.load_workbook(self.path, read_only=True, data_only=True)
            ws = wb[sheet]
            cnt = ws.max_row - FIRST_DATA_ROW + 1
            wb.close()
            return max(0, cnt)
        except Exception:
            return 0

    def insert_or_update(self, ident, short_fio, group, date_str, status="сдал"):
        wb = openpyxl.load_workbook(self.path)
        try:
            if group in wb.sheetnames:
                ws = wb[group]
            else:
                ws = wb.create_sheet(group)
                ws.cell(row=HEADER_ROW, column=COL_A, value=HEADER_A)
                ws.cell(row=HEADER_ROW, column=COL_B, value=HEADER_B)
                ws.cell(row=HEADER_ROW, column=COL_C, value=HEADER_C)
                ws.cell(row=HEADER_ROW, column=COL_D, value=HEADER_D)
            rows = _raw_rows(ws)
            ident_n = norm(ident)
            ident_raw = str(ident).strip()
            # ФИО больше не храним: только обезличенная метка «Студент<зачётка>».
            short = "Студент" + ident_raw
            matched = [(i, r) for i, r in enumerate(rows) if r[0] == ident_n]
            if matched:
                rows[matched[0][0]] = (ident_n, ident_raw, short, date_str, status)
            else:
                pos = 0
                new_key = norm(short or ident_raw)
                for i, r in enumerate(rows):
                    row_key = norm(r[2] or r[1] or "")
                    if new_key < row_key:
                        break
                    pos = i + 1
                rows.insert(pos, (ident_n, ident_raw, short, date_str, status))
            ensure_sorted(ws, rows)
            self._mtime = None
            wb.save(self.path)
            return "ok"
        finally:
            wb.close()