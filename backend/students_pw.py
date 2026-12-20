# -*- coding: utf-8 -*-
"""Реестр «студент -> уникальный пароль» в отдельном Excel: data/students_passwords.xlsx.

Лист = группа (как в data/groups.xlsx). Столбцы:
  A «Зачетка» | B «ФИО» | C «Пароль» | D «Попытки (макс 3)» | E «Последняя сдача» |
  F «Статус» | G «Средний балл по попыткам (округл. вверх)»

Пароль выдаётся один раз при создании реестра (tools/gen_students_passwords.py):
уникальный 8-символьный, без похожих символов (0/O/1/l/I). Проверка при загрузке работы
и при просмотре результатов: работа принимается только от студента, который есть в реестре
группы И ввёл свой пароль. Обновление попыток/последней сдачи/среднего балла — здесь же.
"""
import os
import random
import threading
from datetime import datetime

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PW_FILE = os.path.join(ROOT, "data", "students_passwords.xlsx")
import os as _os
PW_FILE = _os.environ.get("STUDENTS_PW_FILE") or PW_FILE
GROUPS_FILE = os.path.join(ROOT, "data", "groups.xlsx")

HEADER = ["Зачетка", "ФИО", "Пароль", "Попытки (макс 3)", "Последняя сдача", "Статус",
          "Средний балл по попыткам (округл. вверх)"]
FIRST_ROW = 2

_AMBIG = "0O1lI"
_POOL = [c for c in "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789"]
_LOCK = threading.Lock()


def _resolve(path):
    return path if os.path.isabs(path) else os.path.join(ROOT, path)


def _make_password():
    return "".join(random.choice(_POOL) for _ in range(8))


def _unique_password(existing):
    for _ in range(200):
        p = _make_password()
        if p not in existing:
            return p
    return _make_password()


def ensure_file_exists(groups_path=None, pw_path=None):
    """Создаёт файл реестра (листы = группы из groups.xlsx, шапка) если его нет. Возвращает путь."""
    gp = groups_path or GROUPS_FILE
    pp = pw_path or PW_FILE
    if os.path.exists(pp):
        return pp
    os.makedirs(os.path.dirname(pp) or ".", exist_ok=True)
    names = []
    try:
        wb = openpyxl.load_workbook(gp, read_only=True, data_only=True)
        names = [ws.title for ws in wb.worksheets if ws.title]
        wb.close()
    except Exception:
        names = ["ПИ-01", "ПИ-02", "ПИ-03"]
    wb = openpyxl.Workbook()
    for i, name in enumerate(names):
        ws = wb.active if i == 0 else wb.create_sheet(name)
        ws.title = name
        for j, h in enumerate(HEADER, start=1):
            ws.cell(row=1, column=j, value=h)
    wb.save(pp)
    return pp


def _sheet(wb, group):
    if group in wb.sheetnames:
        return wb[group]
    ws = wb.create_sheet(group)
    for j, h in enumerate(HEADER, start=1):
        ws.cell(row=1, column=j, value=h)
    return ws


def _rows(ws):
    rows = []
    for row in ws.iter_rows(min_row=FIRST_ROW, max_col=len(HEADER), values_only=True):
        a = row[0]
        if a is None or not str(a).strip():
            break
        rows.append([row[i] if i < len(row) else None for i in range(len(HEADER))])
    return rows


def _write_rows(ws, rows):
    for i, r in enumerate(rows):
        rr = FIRST_ROW + i
        for j in range(len(HEADER)):
            ws.cell(row=rr, column=j + 1, value=r[j])
    last = FIRST_ROW + len(rows)
    if ws.max_row > last:
        ws.delete_rows(last + 1, ws.max_row - last)


def _norm_a(v):
    from .norm import norm
    return norm(str(v or ""))


def find_row(group, ident, path=None):
    """(wb, ws, row_index_or_None, raw_ident, fio, password) — открывает файл. Не бросает исключений наружу."""
    pp = path or PW_FILE
    try:
        wb = openpyxl.load_workbook(pp)
        ws = wb[group] if group in wb.sheetnames else None
        if ws is None:
            wb.close()
            return None
        ident_n = _norm_a(ident)
        rows = _rows(ws)
        for i, r in enumerate(rows):
            if _norm_a(r[0]) == ident_n:
                return wb, ws, i, r
        wb.close()
        return None
    except Exception:
        try:
            wb.close()
        except Exception:
            pass
        return None


def check_password(group, ident, password, path=None):
    """('ok', fio, password) | ('no_registry', '', '') | ('no_student', '', '') | ('bad', '', '')"""
    f = find_row(group, ident, path)
    if f is None:
        sheet_missing = True
        try:
            wb = openpyxl.load_workbook(path or PW_FILE)
            sheet_missing = group not in wb.sheetnames
            wb.close()
        except Exception:
            sheet_missing = True
        if sheet_missing:
            return "no_registry", "", ""
        return "no_student", "", ""
    wb, ws, i, r = f
    try:
        stored = (r[2] or "").strip()
        fio = (r[1] or "").strip()
        if not password or not str(password).strip():
            return "empty", fio, stored
        if str(password).strip() != stored:
            return "bad", fio, stored
        return "ok", fio, stored
    finally:
        wb.close()


def upsert_student(group, ident, fio_short="", password=None, path=None):
    """Добавляет/обновляет студента в листе группы; пароль создаёт уникальный, если пуст/нет."""
    pp = path or PW_FILE
    ensure_file_exists(path=pp)
    with _LOCK:
        wb = openpyxl.load_workbook(pp)
        try:
            ws = _sheet(wb, group)
            rows = _rows(ws)
            existing_pw = {str(r[2] or "").strip() for r in rows if str(r[2] or "").strip()}
            ident_n = _norm_a(ident)
            matched = [(i, r) for i, r in enumerate(rows) if _norm_a(r[0]) == ident_n]
            new_pw = password or (matched[0][1][2] if matched and matched[0][1][2] else None)
            if not new_pw:
                new_pw = _unique_password(existing_pw)
            row = [str(ident).strip(), str(fio_short).strip(), str(new_pw).strip(),
                   matched[0][1][3] if matched and matched[0][1][3] is not None else 0,
                   matched[0][1][4] if matched and matched[0][1][4] is not None else "",
                   matched[0][1][5] if matched and matched[0][1][5] is not None else "",
                   matched[0][1][6] if matched and matched[0][1][6] is not None else ""]
            if matched:
                rows[matched[0][0]] = row
            else:
                rows.append(row)
            _write_rows(ws, rows)
            wb.save(pp)
            return row
        finally:
            wb.close()


def update_attempts(group, ident, attempts, path=None):
    pp = path or PW_FILE
    try:
        f = find_row(group, ident, pp)
        if not f:
            return False
        wb, ws, i, r = f
        r[3] = max(0, min(3, int(attempts or 0)))
        rows = _rows(ws)
        rows[i] = r
        _write_rows(ws, rows)
        wb.save(pp)
        return True
    except Exception:
        return False


def update_last(group, ident, date_str, status, avg_ceil=None, path=None):
    pp = path or PW_FILE
    try:
        f = find_row(group, ident, pp)
        if not f:
            return False
        wb, ws, i, r = f
        r[4] = date_str
        r[5] = status
        if avg_ceil is not None:
            r[6] = int(avg_ceil)
        rows = _rows(ws)
        rows[i] = r
        _write_rows(ws, rows)
        wb.save(pp)
        return True
    except Exception:
        return False


def rebuild_from_groups(groups_path=None, pw_path=None):
    """Пересоздаёт реестр из groups.xlsx: добавляет отсутствующих студентов с новыми паролями,
    существующие пароли/попытки/средний балл сохраняет."""
    gp = groups_path or GROUPS_FILE
    pp = pw_path or ensure_file_exists(gp, (pw_path or PW_FILE))
    from .norm import norm
    roster = {}
    try:
        wb = openpyxl.load_workbook(gp, read_only=True, data_only=True)
        for ws in wb.worksheets:
            g = ws.title
            rows = []
            for row in ws.iter_rows(min_row=2, max_col=2, values_only=True):
                a = row[0]
                if a is None or not str(a).strip():
                    continue
                if str(a).strip().lower() in ("номер зачетки", "номер зачётки", "зачетки", "зачётки", "фио", "фамилия"):
                    continue
                rows.append((str(a).strip(), str(row[1] or "").strip() if len(row) > 1 and row[1] else ""))
            roster[g] = rows
        wb.close()
    except Exception:
        roster = {}
    with _LOCK:
        wb = openpyxl.load_workbook(pp)
        for g, rows in roster.items():
            ws = _sheet(wb, g)
            cur = _rows(ws)
            known = {norm(str(r[0] or "")): r for r in cur}
            for ident, fio in rows:
                if norm(ident) in known:
                    continue
                existing_pw = {str(r[2] or "").strip() for r in cur if str(r[2] or "").strip()}
                cur.append([ident, fio, _unique_password(existing_pw), 0, "", "", ""])
            _write_rows(ws, cur)
        # листы групп, которых уже нет в groups.xlsx, не удаляем (история)
        wb.save(pp)
    return pp