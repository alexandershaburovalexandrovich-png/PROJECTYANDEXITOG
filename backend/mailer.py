# -*- coding: utf-8 -*-
"""Отправка PDF с результатами проверки на почту студента (SMTP).

Настройки — переменные окружения (см. standards.SMTP_*). Если SMTP не настроен,
функция честно возвращает ошибку с понятным текстом: «почтовый сервер не настроен
на сервере» — это лучше, чем молча терять письмо. Сырых паролей в коде нет."""
import os
import re
import smtplib
from email.message import EmailMessage

from . import standards

_EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]{2,}$")


def is_valid_email(addr):
    return bool(addr and _EMAIL_RE.match(str(addr).strip()))


def send_result_pdf(to_addr, pdf_path, ident, group):
    """Отправляет файл pdf_path на to_addr. Возвращает (ok: bool, message: str)."""
    to_addr = (to_addr or "").strip()
    if not is_valid_email(to_addr):
        return False, "Укажите корректный адрес электронной почты (например student@urfu.ru)."
    host = (standards.SMTP_HOST or "").strip()
    user = (standards.SMTP_USER or "").strip()
    if not host or not user:
        return False, ("Почтовый сервер не настроен на стороне системы (нет SMTP_HOST/SMTP_USER). "
                       "Результаты можно скачать кнопкой «Скачать PDF» и показать преподавателю.")
    try:
        with open(pdf_path, "rb") as f:
            pdf_bytes = f.read()
    except OSError as e:
        return False, f"Не удалось прочитать файл результатов: {e}"

    subj = standards.RESULT_EMAIL_SUBJECT
    body = ("Здравствуйте!\n\n"
            f"Во вложении — результаты проверки вашей лабораторной работы (зачётка № {ident}, группа {group}).\n"
            "Таблица содержит критерии оценивания и набранные баллы (в скобках — максимальные баллы по "
            "каждому параметру), учёт ответов на блиц-вопросы, штраф за попытки и итог.\n\n"
            "Это письмо отправлено автоматически системой проверки лабораторных работ.")
    msg = EmailMessage()
    msg["From"] = f"{standards.RESULT_SENDER_NAME} <{standards.SMTP_FROM or user}>"
    msg["To"] = to_addr
    msg["Subject"] = subj
    msg.set_content(body, charset="utf-8")
    fname = os.path.basename(pdf_path) if os.path.isabs(pdf_path) else (standards.RESULT_PDF_PREFIX + ident + ".pdf")
    try:
        msg.add_attachment(pdf_bytes, maintype="application", subtype="pdf", filename=fname)
    except Exception:
        msg.add_attachment(pdf_bytes, maintype="application", subtype="octet-stream", filename="result.pdf")

    try:
        smtp = smtplib.SMTP(host, int(standards.SMTP_PORT), timeout=int(standards.SMTP_TIMEOUT))
        if standards.SMTP_USE_TLS:
            smtp.starttls()
        if user and standards.SMTP_PASS is not None:
            smtp.login(user, standards.SMTP_PASS)
        smtp.send_message(msg)
        smtp.quit()
        return True, "Результаты отправлены на почту студента."
    except Exception as e:
        return False, f"Не удалось отправить письмо: {type(e).__name__}: {str(e)[:160]}"