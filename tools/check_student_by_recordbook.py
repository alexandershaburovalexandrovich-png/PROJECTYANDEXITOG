# -*- coding: utf-8 -*-
"""Инструмент: проверка уникального номера (пароля) студента из базы по номеру зачётной книжки.

Назначение: студент вводит номер зачётной книжки (РИ-ХХХХХХ) на сайте — этот скрипт
проверяет по базе `data/students_passwords.xlsx` (реестр «зачётка -> уникальный пароль»),
что такой номер зарегистрирован, и возвращает закреплённый за ним уникальный пароль
(«уникальный номер»), группу и статус. Используется, чтобы проверить/напечатать
учётные данные конкретного студента без ФИО (ФИО в базе не хранятся — обезличено).

Запуск:
  python tools/check_student_by_recordbook.py РИ-100001          # одна зачётка
  python tools/check_student_by_recordbook.py --all              # весь реестр
  python tools/check_student_by_recordbook.py РИ-100001 --group ПИ-01   # с указанием группы

Выход: [ok] Зачетка | Группа | Уникальный номер(пароль) | Статус | Последняя сдача
       либо [not_found] / [no_registry].
"""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PW_FILE = os.path.join(ROOT, "data", "students_passwords.xlsx")
GROUPS_FILE = os.path.join(ROOT, "data", "groups.xlsx")

try:
    import openpyxl
except ImportError:
    sys.exit("Нет openpyxl: pip install openpyxl")


def norm(s):
    return str(s or "").strip().lower().replace("ё", "е")


def load_registry(path=None):
    p = path or PW_FILE
    if not os.path.exists(p):
        return None
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    out = {}
    for ws in wb.worksheets:
        g = ws.title
        for row in ws.iter_rows(min_row=2, values_only=True):
            a = row[0] if len(row) > 0 else None
            if a is None or not str(a).strip():
                continue
            ident = str(a).strip()
            password = str(row[2] or "").strip() if len(row) > 2 else ""
            status = str(row[5] or "").strip() if len(row) > 5 else ""
            last = str(row[4] or "").strip() if len(row) > 4 else ""
            out.setdefault(g, {})[norm(ident)] = (ident, password, status, last)
    wb.close()
    return out


def load_groups(path=None):
    p = path or GROUPS_FILE
    if not os.path.exists(p):
        return {}
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    out = {}
    for ws in wb.worksheets:
        g = ws.title
        for row in ws.iter_rows(min_row=2, values_only=True):
            a = row[0] if len(row) > 0 else None
            if a is None or not str(a).strip():
                continue
            out.setdefault(g, []).append(str(a).strip())
    wb.close()
    return out


def find(registry, groups, ident, group_hint=""):
    ident_n = norm(ident)
    if not ident_n:
        return None
    ordered = list(registry.keys())
    if group_hint and norm(group_hint) in registry:
        ordered = [norm(group_hint)] + [k for k in ordered if k != norm(group_hint)]
    for g in ordered:
        if ident_n in registry[g]:
            ident, pw, status, last = registry[g][ident_n]
            return {"group": g, "ident": ident, "password": pw, "status": status, "last": last}
    return None


def main(argv):
    all_mode = "--all" in argv
    group_hint = ""
    if "--group" in argv:
        i = argv.index("--group")
        group_hint = argv[i + 1] if i + 1 < len(argv) else ""
    idents = [a for a in argv if not a.startswith("--") and a != group_hint]

    registry = load_registry()
    if registry is None:
        print("[no_registry] Реестр паролей не найден: " + PW_FILE)
        return 1
    groups = load_groups()

    if all_mode:
        count = 0
        for g in sorted(registry):
            for ident in sorted(registry[g]):
                ident, pw, status, last = registry[g][ident]
                print(f"[ok] {ident} | {g} | {pw or '—'} | {status or '—'} | {last or '—'}")
                count += 1
        print(f"Всего записей в реестре: {count}")
        return 0

    if not idents:
        print("Укажите номер зачётной книжки: python tools/check_student_by_recordbook.py РИ-100001")
        print("или: python tools/check_student_by_recordbook.py --all")
        return 2

    rc = 0
    for ident in idents:
        hit = find(registry, groups, ident, group_hint)
        if not hit:
            print(f"[not_found] Зачётка «{ident}» не найдена в реестре студентов. Проверьте номер и группу.")
            rc = 1
        else:
            print(f"[ok] {hit['ident']} | {hit['group']} | {hit['password'] or '—'} "
                  f"| {hit['status'] or '—'} | {hit['last'] or '—'}")
    return rc


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))