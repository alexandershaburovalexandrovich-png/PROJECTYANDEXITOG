# -*- coding: utf-8 -*-
"""Создаёт/обновляет data/students_passwords.xlsx из data/groups.xlsx.

Студенты всех листов-групп получают уникальный 8-символьный пароль. Существующие пароли,
попытки и средний балл сохраняются (перегенерируются только пустые). Запуск:
  python tools/gen_students_passwords.py
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from backend.students_pw import ensure_file_exists, rebuild_from_groups  # noqa

if __name__ == "__main__":
    gp = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "groups.xlsx")
    pp = ensure_file_exists(gp)
    rebuild_from_groups(gp, pp)
    print("OK: " + pp)