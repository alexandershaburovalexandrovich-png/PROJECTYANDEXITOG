# -*- coding: utf-8 -*-
"""Эталоны и политика проверки. Всё настраивается одной строкой здесь."""
import os

# --- Эталоны титульного листа (сравнение после norm()) ---
DEPARTMENT = "кафедра интеллектуальных информационных систем урфу"
INSTITUTES = ("инфо урфу", "институт новых информационных технологий урфу")
CITY = "екатеринбург"
YEAR = "2026"

# --- Оформление ---
FONT_NAME = "Times New Roman"      # подстрока, регистронезависимо
FONT_SIZE_PT = 14.0                # кегль
STYLE_RATIO = 0.80                 # доля символов «правильного» шрифта на стр.1
FONT_TOLERANCE_PT = 0.5            # допуск кегля в pdf (13.5–14.5)

# --- Политика приёма ---
BLOCKING = ("department", "institute", "city", "year")   # style и anonymization НЕ блокируют
ATTEMPTS_MAX = 3
WINDOW_MINUTES = 60
PENALTIES = (0, 5, 10)             # индекс = номер успешной попытки минус 1
PILLORY = False                     # True -> style попадает в BLOCKING (не используется по умолчанию)

# --- Анонимизация ---
GROUPS_FILE = "data/groups.xlsx"   # путь от корня проекта (или абсолютный)
GROUP_HEADER_MODE = "auto"          # auto | skip | noskip
KEY_MODE = "record_book"            # fio_group (ФИО+группа) | record_book (номер зачётки РИ-ХХХХХХ)
RECORD_BOOK_RE = r"^[Рр][Ии]-\d{6}$"  # строгий формат поля «Зачетка» в record_book-режиме
ANONYM_LABEL = "№ {number}"          # что пишем вместо номера зачётки/ФИО в принятой копии
ANONYM_SCOPE = {"docx": "document", "pdf": "page1"}   # document | page1 для docx не применяется

# --- Лимиты ---
MAX_FILE_BYTES = 10 * 1024 * 1024
MAX_PDF_PAGES = 60
PREVIEW_LEN = 900
FOUND_TRUNCATE = 60

# --- PDF: OCR нет (честный отказ: скан без текстового слоя не принимается) ---
PDF_OCR_SUPPORTED = False
PDF_OCR_NOTE = "OCR не выполняется: пришлите .docx или PDF с текстовым слоем (скан не распознан как текст)."

# --- Вопросы после проверки (п. 3 инструкции) ---
QUESTIONS_FILE = "data/questions_bank.json"   # банк вопросов: bank + generated + sessions
QUESTIONS_STATE = "data/sessions_state.json"  # раунд-робин-состояние сессий (не ФИО, только счётчики)
WORK_NUMERIC_FILE = "data/work_numeric.json"  # реальные числа из сводной таблицы работы: key -> {id: [lo,hi]}
SESSION_QUESTIONS = 4            # вопросов на сессию
SHORT_LIMIT = (5, 10)            # секунд, короткий вопрос (вводная <= 60 симв. и <= 3 предл.)
BIG_LIMIT = (20, 30)             # секунд, большая вводная часть (> 60 симв. или > 3 предл.)
ANSWER_MAX_CHARS = 60            # лимит ответа
ANSWER_MAX_SENTENCES = 3         # лимит предложений в ответе
QUESTION_SCORE = {"correct": 5, "wrong": -5}  # +5 / -5 из общего

# --- Итоговая таблица результатов студента (автоматически проверяемая часть) ---
# id критерия -> (подпись в таблице, максимальный балл). Статус 'ok' -> полный балл,
# 'warn'/'unknown' -> половина, иначе 0. Анонимизация: 'ok'/'applied' -> полный балл.
RESULT_CRITERIA = [
    ("department", "Кафедра на титульном листе", 12),
    ("institute", "Институт на титульном листе", 12),
    ("city", "Город на титульном листе", 12),
    ("year", "Год на титульном листе", 12),
    ("style", "Оформление титульного листа (шрифт/кегль)", 12),
    ("anonymization", "Анонимизация сохранённой копии", 10),
]
# Блиц-вопросы (п. 3): по 2 балла за правильный ответ, максимум 10 (5 вопросов).
QUESTION_MAX = 10
QUESTION_CORRECT_BONUS = 2
QUESTION_CORRECT_LIMIT = 5
RESULT_PDF_DIR = "data/results_pdfs"  # каталог для PDF «РезультатыПроверки...»
RESULT_PDF_PREFIX = "РезультатыПроверкиЛабораторнойРаботыСтудента№"
# Жёсткий потолок итога (сумма максимумов критериев + вопросы), ниже не бывает.
RESULT_MAX_TOTAL = sum(m for _, _, m in RESULT_CRITERIA) + QUESTION_MAX

# --- Почта (SMTP). Если не заданы — отправка честно отклоняется с понятной подсказкой. ---
SMTP_HOST = os.environ.get("SMTP_HOST", "")
SMTP_PORT = int(os.environ.get("SMTP_PORT", "587") or "587")
SMTP_USER = os.environ.get("SMTP_USER", "")
SMTP_PASS = os.environ.get("SMTP_PASS", "")
SMTP_FROM = os.environ.get("SMTP_FROM", "") or SMTP_USER
SMTP_USE_TLS = os.environ.get("SMTP_USE_TLS", "1") not in ("0", "false", "False")
SMTP_TIMEOUT = int(os.environ.get("SMTP_TIMEOUT", "20") or "20")
RESULT_EMAIL_SUBJECT = "Результаты проверки лабораторной работы"
RESULT_SENDER_NAME = "Система проверки лабораторных работ"