# -*- coding: utf-8 -*-
"""Запуск: uvicorn backend.app:app --reload --port 8080
Корень проекта = каталог, из которого запущен uvicorn (для относительного data/groups.xlsx)."""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from backend.app import app   # noqa

if __name__ == "__main__":
    import uvicorn
    uvicorn.run("backend.app:app", host="127.0.0.1", port=8080, reload=False)