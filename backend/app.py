# -*- coding: utf-8 -*-
"""FastAPI-сервис проверки титульного листа.

POST /api/check  multipart: file, fio (зачётка РИ-ХХХХХХ в record_book-режиме),
                  fio_short (фамилия + инициалы, напр. «Иванов И.И.»), group
GET  /api/status ?fio=&group=
GET  /api/health
Статика: frontend/
"""
import os
import re
import shutil
import time
import json
from datetime import datetime

from fastapi import FastAPI, File, Form, UploadFile, Body
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from . import standards
from .anonymizer import anonymize, _HAS_PDF
from .checker import extract, run_checks
from .groups import GroupDir
from .mailer import is_valid_email, send_result_pdf
from .norm import norm
from .questions import QuestionBank
from .result_pdf import build_result_pdf
from .results_journal import upsert as journal_upsert
from .students_pw import check_password, ensure_file_exists, update_attempts, update_last
from .store import Store

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(ROOT, "data")
FRONTEND_DIR = os.path.join(ROOT, "frontend")


def _resolve(path):
    if os.path.isabs(path):
        return path
    return os.path.join(ROOT, path)
os.makedirs(DATA_DIR, exist_ok=True)

app = FastAPI(title="Проверка титульного листа", version="0.1.0")
store = Store()
try:
    ensure_file_exists()
except Exception:
    pass
group_dir = GroupDir(os.path.join(ROOT, standards.GROUPS_FILE) if not os.path.isabs(standards.GROUPS_FILE) else standards.GROUPS_FILE)
question_bank = QuestionBank()
GROUPS_NOT_LOADED = "Справочник групп не загружен (data/groups.xlsx). Обратитесь к методисту."
QUESTIONS_NOT_LOADED = "Банк вопросов не загружен (data/questions_bank.json). Обратитесь к методисту."


def _registry_gate(ident, sheet, password):
    """Проверка уникального пароля студента из реестра data/students_passwords.xlsx.
    Работа принимается только от студента, который есть в реестре группы (т.е. относится к
    группе, для которой выданы пароли) И ввёл свой пароль."""
    status, fio, stored = check_password(sheet or "без-группы", ident, password or "")
    if status == "no_registry":
        return err_json(503, "no_password_registry", "Реестр паролей студентов не создан",
                        "Создайте data/students_passwords.xlsx (tools/gen_students_passwords.py).")
    if status == "no_student":
        return err_json(403, "not_in_registry", "Студент не найден в реестре группы",
                        "Пароли выданы только студентам группы. Студенты других групп не могут сдавать работы.")
    if status == "empty":
        return err_json(422, "no_password", "Введите уникальный пароль студента",
                        "Введите пароль из файла students_passwords.xlsx, закреплённый за вашей зачёткой.")
    if status == "bad":
        return err_json(403, "bad_password", "Пароль неверен (или не закреплён за этим студентом)",
                        "Введите уникальный пароль из файла students_passwords.xlsx для своей зачётки.")
    return None


def _attempt_info(key):
    try:
        count = store.attempt_count(key)
        return count
    except Exception:
        return 0


def _cleanup_tmp_files():
    """Убрать мусорные _tmp_* файлы в data/ (упавшие выдачи до os.remove)."""
    try:
        for name in os.listdir(DATA_DIR):
            if name.startswith("_tmp_"):
                try:
                    os.remove(os.path.join(DATA_DIR, name))
                except OSError:
                    pass
    except OSError:
        pass


_cleanup_tmp_files()


def err_json(status_code, code, title, hint=""):
    return JSONResponse(status_code=status_code, content={"ok": False, "code": code, "title": title, "hint": hint})


def win_iso(ms):
    from datetime import datetime
    return datetime.fromtimestamp(ms / 1000).strftime("%d.%m %H:%M")


def penalty_of(attempt):
    idx = max(0, min(len(standards.PENALTIES) - 1, attempt - 1))
    return standards.PENALTIES[idx]


def safe_name(n):
    return "file"


def scrub(text, *ident_n_list, repl="№ N"):
    """Стереть вхождения ФИО/зачётки (регистр и «ё» не важны, фамилия+инициалы ловим как окно токенов)."""
    if not text:
        return text or ""
    out = text
    for ident_n in ident_n_list:
        if not ident_n:
            continue
        target = norm(ident_n)
        if not target:
            continue
        words = target.split()
        if not words:
            continue
        if len(words) == 1:
            out = re.sub(re.escape(words[0]), repl, out, flags=re.IGNORECASE)
            continue
        pat = r"\b" + r"\s+".join(re.escape(w) for w in words) + r"\b"
        out = re.sub(pat, repl, out, flags=re.IGNORECASE)
        for w in words:
            if len(w) >= 3:
                out = re.sub(re.escape(w), repl, out, flags=re.IGNORECASE)
    return out


def validate_ident(fio):
    fio_n = norm(fio)
    if not fio_n:
        return err_json(422, "bad_ident", "Укажите идентификатор", "Зачетка РИ-ХХХХХХ (6 цифр) — как в ведомости."), None, None
    if standards.KEY_MODE != "record_book":
        return err_json(422, "mode_not_supported", "Режим ФИО+группа отключён",
                        "По п.1 регламента идентификатор — только номер зачётной книжки РИ-ХХХХХХ (6 цифр)."), None, None
    if not re.fullmatch(standards.RECORD_BOOK_RE, fio.strip()):
        return err_json(422, "bad_record_book", "Неверный формат зачётки",
                        "Номер зачётной книжки — РИ-ХХХХХХ (6 цифр), например РИ-100001."), None, None
    return None, fio_n, norm(fio)


def _preview_from(path, ext):
    try:
        ex = extract(path, ext)
        return (ex.get("text") or "")[:standards.PREVIEW_LEN]
    except Exception:
        return ""


def _work_numeric_path():
    return _resolve(standards.WORK_NUMERIC_FILE)


def _load_work_numeric():
    """Реальные числа из сводной таблицы конкретной работы: key -> {"ranges": {id:[lo,hi]}, "ts": ms}.
    Диапазоны задаются ПРИ ГЕНЕРАЦИИ сессии (по варианту студента) и не живут в банке как фиксы."""
    try:
        with open(_work_numeric_path(), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _save_work_numeric(m):
    try:
        p = _work_numeric_path()
        os.makedirs(os.path.dirname(p) or ".", exist_ok=True)
        tmp = p + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(m, f, ensure_ascii=False, indent=2)
        os.replace(tmp, p)
    except Exception:
        pass


def _work_numeric_for(key):
    return (_load_work_numeric().get(key) or {}).get("ranges", {})


def _ints_from_work(text):
    r"""Маленькие числа текста работы (итерации/корни/погрешности сводной таблицы).
    6-значная зачётка и год 2026 отсекаются границами \b\d{1,4}\b + потолком 199."""
    nums, seen = [], set()
    for tok in re.findall(r"\b\d{1,4}\b", text or ""):
        n = int(tok)
        if 1 <= n <= 199 and n not in seen:
            seen.add(n)
            nums.append(n)
    return nums


def _derive_work_ranges(text):
    """Первые 4 малых числа текста (порядок появления) → диапазоны вопросов 7-10 (±1, min 1).
    Г6 не трогаем (арифметика внутри вопроса, фикс-банк). Пустой текст → {} (банк-пример)."""
    nums = _ints_from_work(text)
    out = {}
    for i, qid in enumerate(("7", "8", "9", "10")):
        if i < len(nums):
            n = nums[i]
            out[qid] = [max(1, n - 1), n + 1]
    return out


def validate_short(fio_short):
    s = (fio_short or "").strip()
    if not s:
        return None, s
    if standards.KEY_MODE == "record_book":
        if "." not in s or len(s) < 4:
            return err_json(422, "bad_fio_short", "Укажите ФИО (фамилия + инициалы)", "Формат «Иванов И.И.». Как на титульном листе.")
        if re.fullmatch(standards.RECORD_BOOK_RE, s):
            return err_json(422, "bad_fio_short", "В поле «ФИО» не нужно вписывать номер зачётки", "Номер зачётки — отдельное поле «Зачетка».")
    return None, s


FIO_INITIAL_RE = re.compile(r"[А-ЯЁ][а-яё0-9]+[ \t]+[А-ЯЁ]\.[ \t]*[А-ЯЁ]\.")
FIO_FULL_RE = re.compile(r"(?<![а-яё])[А-ЯЁ][а-яё0-9]+[ \t]+[А-ЯЁ][а-яё0-9]+[ \t]+[А-ЯЁ][а-яё0-9]+(?![а-яё])")
FIO_WORD_RE = re.compile(r"(^|\s)(иванов\w*|петров\w*|сидоров\w*|тестов\w*|никто|андреев\w*|борисов\w*|алымов\w*)($|\s)", re.IGNORECASE)


def detect_fio_in_text(text):
    """Возвращает строку-упоминание ФИО в тексте работы или None."""
    if not text:
        return None
    for m in FIO_INITIAL_RE.finditer(text):
        return m.group(0).strip()
    for m in FIO_FULL_RE.finditer(text):
        return m.group(0).strip()
    for m in FIO_WORD_RE.finditer(text):
        return m.group(2).strip()
    return None


def find_student(ident, group):
    """В record_book-режиме лист группы берётся из поля group (регистрация любого нового
    номера — запись в реестр создаётся на листе группы при приёме; whitelist-список не
    обязателен). В fio_group-режиме — строго по справочнику."""
    ident_n = norm(ident)
    try:
        res = group_dir.group_of(ident, group)
    except FileNotFoundError:
        return "no_dir", None, None, ""
    if res.get("status") == "found":
        return "ok", res["group"], res["number"], res["key"]
    if standards.KEY_MODE == "record_book" and (group or "").strip():
        sheet = str(group).strip()
        return "ok", sheet, None, f"{sheet}:{ident_n}"
    if res.get("status") == "ambiguous":
        return "ambiguous", res["groups"], None, ""
    return "not_found", None, None, ""


@app.get("/api/health")
def health():
    return {"ok": True, "year": standards.YEAR, "attempts_max": standards.ATTEMPTS_MAX,
            "window_min": standards.WINDOW_MINUTES, "key_mode": standards.KEY_MODE,
            "questions_bank": question_bank.diagnostics()}


@app.get("/api/questions/session")
def questions_session(fio: str = "", group: str = "", numeric_overrides: str = ""):
    """Выдать следующую сессию из 4 вопросов (по session_pick). Ключ = group:зачётка (без ФИО).
    numeric_overrides — JSON-строка {"id": [lo, hi]} — реальные диапазоны из сводной таблицы
    конкретного студента (числовой ответ по варианту); диапазоны остаются на сервере."""
    ident = (fio or "").strip()
    if not ident:
        return err_json(422, "bad_ident", "Укажите зачётку (РИ-ХХХХХХ)", "Поле «Зачетка» как при загрузке работы.")
    if not re.fullmatch(standards.RECORD_BOOK_RE, ident):
        return err_json(422, "bad_record_book", "Неверный формат зачётки",
                        "Номер зачётной книжки — РИ-ХХХХХХ (6 цифр), например РИ-100001.")
    overrides = {}
    if numeric_overrides.strip():
        try:
            overrides = json.loads(numeric_overrides)
        except Exception:
            overrides = {}
    key = (group.strip() or "без-группы") + ":" + norm(ident)
    res = question_bank.next_session(key, numeric_overrides=question_bank.work_numeric_for(key))
    sess = res.get("session") or {}
    client_questions = []
    for slot in sess.get("questions", []):
        client_questions.append({
            "id": slot.get("id"),
            "question": slot.get("question"),
            "answer_type": slot.get("answer_type"),
            "class": slot.get("class"),
            "limit_seconds": slot.get("limit_seconds"),
            "timer": slot.get("timer"),
            "intro_chars": slot.get("intro_chars"),
            "intro_sentences": slot.get("intro_sentences"),
            "answer_max_chars": standards.ANSWER_MAX_CHARS,
            "answer_max_sentences": standards.ANSWER_MAX_SENTENCES,
        })
    rules_brief = ("4 вопроса по численным методам: 2 коротких (5-10 с) и 2 с большой вводной частью "
                   "(20-30 с). Время зависит от длины вопроса. Ответ до 60 символов и 3 предложений. "
                   "Правильный +5, неправильный или пропуск по таймеру -5. Регистр не важен, "
                   "до 2-3 ошибок в словах допускаются. Нажмите «Готов», чтобы начать.")
    return {"ok": True, "key": key, "session_id": sess.get("id"), "from_pool": res.get("from_pool"),
            "rules": rules_brief, "server_now_ms": int(time.time() * 1000) if False else int(__import__('time').time() * 1000),
            "questions": client_questions}


@app.post("/api/questions/answer")
async def questions_answer(payload: dict = Body(...)):
    """Проверить один ответ по слоту сессии. Тело: {fio, group, session_id, question_id, answer, timed}."""
    ident = (payload.get("fio") or "").strip()
    group = (payload.get("group") or "").strip()
    session_id = payload.get("session_id") or ""
    question_id = payload.get("question_id") or ""
    answer = payload.get("answer")
    timed = bool(payload.get("timed"))
    if not ident or not re.fullmatch(standards.RECORD_BOOK_RE, ident):
        return err_json(422, "bad_record_book", "Укажите зачётку (РИ-ХХХХХХ)", "Как при загрузке работы.")
    slot = question_bank.get_slot(session_id, question_id)
    if slot is None:
        return err_json(404, "unknown_question", "Вопрос не найден в этой сессии", "Обновите сессию и ответьте снова.")
    result = question_bank.grade(slot, answer, timed=timed)
    key = (group or "без-группы") + ":" + norm(ident)
    question_bank.record_answer(key, session_id, question_id, (answer or ""), result)
    try:
        store.record_question_delta(key, session_id, question_id, slot.get("answer_type", "text"),
                                    result.get("correct"), result.get("delta"), (answer or "")[:200])
    except Exception:
        pass
    session_delta = store.question_delta_sum(key, session_id)
    return {"ok": True, "key": key, "session_id": session_id, "question_id": question_id,
            "correct": result.get("correct"), "delta": result.get("delta"),
            "session_delta": session_delta,
            "answer_type": slot.get("answer_type"), "note": result.get("note", ""),
            "score_rule": "правильный +5 / неправильный -5 из общего балла"}


@app.get("/api/status")
def status(fio: str = "", group: str = "", session_id: str = ""):
    err, fio_n, _ = validate_ident(fio)
    if err:
        return err
    st_code, sheet, number, key = find_student(fio, group)
    if st_code == "no_dir":
        return err_json(503, "groups_not_loaded", GROUPS_NOT_LOADED, "")
    if st_code == "not_found":
        return err_json(422, "not_found", "Идентификатор не найден в списке групп", "Проверьте написание зачётки (как в ведомости) и группу.")
    if st_code == "ambiguous":
        return err_json(422, "ambiguous", "Идентификатор найден в нескольких группах", f"Уточните группу: {', '.join(sheet)}")
    st = store.attempt_state(key)
    if st["state"] == "exhausted":
        return err_json(429, "attempts_exhausted", "Попытки на этот час исчерпаны",
                        f"Приём откроется в {win_iso(st['window_expires'])}. Попыток в окне — {standards.ATTEMPTS_MAX}.")
    jn = store.journal_note(key, session_id or None)
    return {"ok": True, "key_display": f"{fio} ({sheet})", "attempt": st["attempt"],
            "attempts_left": st["left"], "window_expires": st["window_expires"],
            "penalty_if_accepted_now": penalty_of(st["attempt"]),
            "question_delta_total": jn["question_delta_total"],
            "question_delta_session": jn["question_delta_session"],
            "last_penalty": jn["last_penalty"],
            "journal_total": jn["journal_total"]}


def _resolve_key(ident, group):
    """Возвращает (err_or_None, key, sheet) для итогов по зачётке (как при сдаче)."""
    err, ident_n, _ = validate_ident(ident)
    if err:
        return err, None, None
    st_code, sheet, number, key = find_student(ident, group)
    if st_code == "no_dir":
        return err_json(503, "groups_not_loaded", GROUPS_NOT_LOADED, ""), None, None
    if st_code == "not_found":
        return err_json(422, "not_found", "Идентификатор не найден в списке групп", "Проверьте написание зачётки (как в ведомости) и группу."), None, None
    if st_code == "ambiguous":
        return err_json(422, "ambiguous", "Идентификатор найден в нескольких группах", f"Уточните группу: {', '.join(sheet)}"), None, None
    return None, key, sheet


def _checklist_earned(checklist):
    earned_total = 0
    for cid, label, mmax in standards.RESULT_CRITERIA:
        row = next((r for r in checklist if r.get("id") == cid), None)
        status = (row.get("status") if row else "") or ""
        status_l = str(status).lower()
        if cid == "anonymization" and status_l in ("ok", "applied", "not_found"):
            earned_total += mmax
        elif status_l == "ok":
            earned_total += mmax
        elif status_l in ("warn", "unknown", "partial"):
            earned_total += mmax // 2
    return earned_total


def _result_data(ident, group, key):
    """Собирает таблицу результатов: критерии (баллы/макс), блиц-вопросы, штраф, итог."""
    sub = store.latest_submission(key)
    checklist = sub["checklist"] if sub else []
    rows = []
    for n, (cid, label, mmax) in enumerate(standards.RESULT_CRITERIA, start=1):
        row = next((r for r in checklist if r.get("id") == cid), None)
        status = row.get("status", "not_submitted") if row else "not_submitted"
        if cid == "anonymization" and str(status).lower() in ("ok", "applied", "not_found"):
            earned = mmax
        elif str(status).lower() == "ok":
            earned = mmax
        elif str(status).lower() in ("warn", "unknown", "partial"):
            earned = mmax // 2
        else:
            earned = 0
        rows.append({"n": n, "id": cid, "label": label,
                     "status": status if status != "not_submitted" else "не сдавал",
                     "earned": earned, "max": mmax})
    earned_total = _checklist_earned(checklist)
    correct = store.correct_answers_count(key)
    qrows = [{"n": i + 1, "question": "Блиц-вопрос " + str(q.get("question_id") or (i + 1)), "answer": (q.get("answer") or "")[:60],
              "correct": q.get("correct"), "delta": q.get("delta", 0)}
             for i, q in enumerate(store.question_rows(key))]
    question_earned = min(correct, standards.QUESTION_CORRECT_LIMIT) * standards.QUESTION_CORRECT_BONUS
    question_earned = min(question_earned, standards.QUESTION_MAX)
    max_total = standards.RESULT_MAX_TOTAL
    penalty = store.last_penalty(key)
    final = max(0, min(100, earned_total + question_earned - penalty))
    return {"ok": True, "criteria": rows, "questions": qrows,
            "question_earned": question_earned, "question_max": standards.QUESTION_MAX,
            "correct_answers": correct, "penalty": penalty,
            "total_earned": earned_total + question_earned, "max_total": max_total,
            "final": final, "submission_found": sub is not None}


@app.get("/api/result")
def result(fio: str = "", group: str = "", password: str = ""):
    """Итоговая таблица результатов (критерии с баллами/максимумами, блиц-вопросы, штраф, попытки, средний балл)."""
    ident = (fio or "").strip()
    err, key, sheet = _resolve_key(ident, group)
    if err:
        return err
    gate = _registry_gate(ident, sheet, password)
    if gate:
        return gate
    data = _result_data(ident, group or "без-группы", key)
    data["key_display"] = f"{ident} ({sheet})"
    data["attempts_used"] = _attempt_info(key)
    data["attempts_max"] = 3
    data["avg_score_ceil"] = store.avg_score_ceil(key)
    return data


@app.get("/api/result/pdf")
def result_pdf(fio: str = "", group: str = "", password: str = ""):
    """Сформировать и сохранить PDF «РезультатыПроверкиЛабораторнойРаботыСтудента№<зачётка>.pdf»."""
    ident = (fio or "").strip()
    err, key, sheet = _resolve_key(ident, group)
    if err:
        return err
    gate = _registry_gate(ident, sheet, password)
    if gate:
        return gate
    data = _result_data(ident, group or "без-группы", key)
    try:
        path = build_result_pdf(ident, sheet or group or "без-группы", data)
    except Exception as e:
        return err_json(500, "pdf_failed", "Не удалось сформировать PDF", f"{type(e).__name__}: {str(e)[:160]}")
    from urllib.parse import quote as _quote
    fname = standards.RESULT_PDF_PREFIX + ident + ".pdf"
    disp = "attachment; filename*=UTF-8''" + _quote(fname, safe="")
    return FileResponse(path, media_type="application/pdf", filename="result.pdf",
                        headers={"Content-Disposition": disp})


@app.post("/api/result/send")
async def result_send(payload: dict = Body(...)):
    """Отправить PDF с результатами на почту студента (поле email, поле password из реестра)."""
    ident = (payload.get("fio") or "").strip()
    group = (payload.get("group") or "").strip()
    email = (payload.get("email") or "").strip()
    pw = (payload.get("password") or "").strip()
    err, key, sheet = _resolve_key(ident, group)
    if err:
        return err
    gate = _registry_gate(ident, sheet, pw)
    if gate:
        return gate
    if not is_valid_email(email):
        return err_json(422, "bad_email", "Некорректный адрес электронной почты",
                        "Формат: student@urfu.ru. Письмо не отправлено.")
    data = _result_data(ident, group or "без-группы", key)
    try:
        path = build_result_pdf(ident, sheet or group or "без-группы", data)
    except Exception as e:
        return err_json(500, "pdf_failed", "PDF сформирован, но не сохранён", f"{type(e).__name__}: {str(e)[:160]}")
    ok, msg = send_result_pdf(email, path, ident, sheet or group or "без-группы")
    if not ok:
        return err_json(502 if "Почтовый сервер не настроен" in msg else 500, "mail_failed", msg,
                        "PDF можно скачать кнопкой «Скачать PDF».")
    return {"ok": True, "message": msg, "ident": ident, "email": email, "pdf": os.path.basename(path)}


@app.post("/api/check")
async def check(file: UploadFile = File(...), fio: str = Form(...), fio_short: str = Form(""), group: str = Form(""), password: str = Form("")):
    err, fio_n, _ = validate_ident(fio)
    if err:
        return err
    vs = validate_short(fio_short)
    if isinstance(vs, JSONResponse):
        return vs
    short = vs[1]
    short_n = norm(short)

    st_code, sheet, number, key = find_student(fio, group)
    if st_code == "no_dir":
        return err_json(503, "groups_not_loaded", GROUPS_NOT_LOADED, "")
    if st_code == "not_found":
        return err_json(422, "not_found", "Идентификатор не найден в списке групп", "Проверьте написание зачётки (как в ведомости) и группу.")
    if st_code == "ambiguous":
        return err_json(422, "ambiguous", "Идентификатор найден в нескольких группах", f"Уточните группу: {', '.join(sheet)}")
    gate = _registry_gate(fio, sheet, password)
    if gate:
        return gate
    st = store.attempt_state(key)
    if st["attempt"] > standards.ATTEMPTS_MAX:
        return err_json(429, "attempts_exhausted", "Попытки (максимум 3) исчерпаны",
                        "Превышено число попыток загрузки работы (максимум 3).")
    if st["state"] == "exhausted":
        return err_json(429, "attempts_exhausted", "Попытки на этот час исчерпаны", f"Приём откроется в {win_iso(st['window_expires'])}.")
    if store.has_submission_for_attempt(key, st["attempt"]):
        return err_json(409, "file_already_uploaded",
                        "На эту попытку уже загружен один файл (по одному файлу на попытку)",
                        "Повторная загрузка вторым файлом на ту же попытку запрещена — дождитесь новой попытки.")

    try:
        data = await file.read()
    except Exception:
        return err_json(422, "bad_file", "Не удалось прочитать файл", "Попробуйте сохранить документ заново.")
    if len(data) > standards.MAX_FILE_BYTES:
        return err_json(413, "too_large", f"Файл больше {standards.MAX_FILE_BYTES // 1024 // 1024} МБ", "Сожмите или пришлите docx.")
    name = file.filename or "upload"
    ext = os.path.splitext(name)[1].lower()
    if ext not in (".docx", ".pdf"):
        return err_json(415, "bad_type", "Принимаются только .docx и .pdf", "Word (рекомендуем) или PDF.")
    is_pdf = data[:5] == b"%PDF-"
    is_docx = data[:2] == b"PK" and b"word/document.xml" in data
    if ext == ".pdf" and not is_pdf:
        return err_json(415, "bad_type", "Файл не является PDF", "Имя «.pdf», внутри не PDF. Пересохраните.")
    if ext == ".docx" and not is_docx:
        return err_json(415, "bad_type", "Файл не является docx", "Имя «.docx», внутри не docx. Пересохраните из Word.")
    if ext == ".pdf" and not _HAS_PDF:
        return err_json(422, "pdf_unsupported", "PDF-анон не собран (нет PyMuPDF)", standards.PDF_OCR_NOTE)
    if ext == ".pdf":
        pdf_pages = len(re.findall(rb'/Type\s*/Page(?![sCc])', data)) or 1
        if pdf_pages > standards.MAX_PDF_PAGES:
            return err_json(422, "too_many_pages", "Слишком много страниц в PDF",
                            "До %d страниц на работу. Сожмите или разбейте файл." % standards.MAX_PDF_PAGES)
    if len(data) < 2:
        return err_json(422, "empty_file", "Файл пустой", "")

    tmp_path = os.path.join(DATA_DIR, f"_tmp_{int(time.time() * 1000)}_{os.getpid()}{ext}")
    try:
        with open(tmp_path, "wb") as f:
            f.write(data)
        ex = extract(tmp_path, ext)
    except Exception as e:
        try:
            os.remove(tmp_path)
        except OSError:
            pass
        return err_json(422, "unreadable", "Не удалось разобрать документ", f"{type(e).__name__}: {str(e)[:120]}")

    if ext == ".pdf" and not (ex.get("text") or "").strip():
        try:
            os.remove(tmp_path)
        except OSError:
            pass
        return err_json(422, "no_text_layer", "В PDF нет текста (возможно, скан)", standards.PDF_OCR_NOTE)

    file_text = ex.get("text") or ""
    fio_hit = detect_fio_in_text(file_text)
    if fio_hit:
        try:
            os.remove(tmp_path)
        except OSError:
            pass
        return err_json(422, "fio_in_file",
                        "Невозможно принять такой файл: в работе упоминаются ФИО",
                        "Уберите фамилию, имя и отчество (в т.ч. инициалы «Фамилия И.О.») с титульного листа и из текста работы. "
                        "Работа принимается только обезличенной — по номеру зачётной книжки. Файл не сохранён.")

    res = run_checks(ex, fio_n, anonym_status="not_applied")
    attempt = st["attempt"]
    store.register_attempt(key)
    accepted = res["accepted"]

    for row in res["checklist"]:
        if row.get("found"):
            row["found"] = scrub(str(row["found"]), fio_n, short_n)

    penalty = 0
    hint = ""
    if accepted:
        ts = int(time.time() * 1000)
        dst = store.submission_path(key, ts, name)
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        af = {"status": "not_found"}
        try:
            af = anonymize(tmp_path, dst, fio, short, number, ext)
        except Exception as e:
            af = {"status": "error", "error": str(e)[:160]}
        if not os.path.exists(dst):
            try:
                shutil.copyfile(tmp_path, dst)
            except OSError as e:
                af = {"status": "error", "error": ((af.get("error") or "") + " копия не записана: " + str(e)[:80])[:240]}
        an_row = next(r for r in res["checklist"] if r["id"] == "anonymization")
        an_row["status"] = af.get("status", "not_found")
        an_row["found"] = af.get("error") or af.get("status", "not_found")
        file_rel = os.path.relpath(dst, DATA_DIR) if os.path.exists(dst) else ""
        number = number if number is not None else group_dir.sheet_row_count(sheet)
        register_error = ""
        try:
            group_dir.insert_or_update(fio, short, sheet, datetime.now().strftime("%d.%m.%Y"), "сдал")
        except Exception as e:
            register_error = f"реестр groups.xlsx: {type(e).__name__}: {str(e)[:120]}"
        store.record_submission(key, attempt, penalty_of(attempt), file_rel, res["checklist"])
        penalty = penalty_of(attempt)
        try:
            update_attempts(sheet, fio, store.attempt_count(key))
        except Exception:
            pass
        try:
            q_for_journal = min(store.correct_answers_count(key), 5) * 2
            earned = _checklist_earned(res["checklist"])
            final = max(0, min(100, earned + q_for_journal - penalty))
            journal_upsert(sheet, fio, short, datetime.now().strftime("%d.%m.%Y"),
                           attempts=store.attempt_count(key), avg_ceil=store.avg_score_ceil(key),
                           q_earned=q_for_journal, penalty=penalty, final=final)
        except Exception:
            pass
        try:
            update_last(sheet, fio, datetime.now().strftime("%d.%m.%Y"), "сдал", avg_ceil=store.avg_score_ceil(key))
        except Exception:
            pass
        try:
            question_bank.set_work_numeric(key, _derive_work_ranges(ex.get("text") or ""))
        except Exception:
            pass
    try:
        os.remove(tmp_path)
    except OSError:
        pass

    st2 = store.attempt_state(key)
    if st2["state"] == "exhausted":
        hint = f"Приём откроется в {win_iso(st2['window_expires'])}."
    else:
        hint = f"Попыток осталось: {st2['left']}."

    jn = store.journal_note(key)
    preview_text = ""
    if accepted and file_rel:
        preview_text = _preview_from(os.path.join(DATA_DIR, file_rel), ext)[:standards.PREVIEW_LEN]
    return {"ok": accepted, "accepted": accepted, "attempt": attempt,
            "attempts_left": st2.get("left", 0), "window_expires": st2.get("window_expires"),
            "penalty": penalty, "key_display": f"{fio} ({sheet})", "checklist": res["checklist"],
            "preview": preview_text, "hint": hint,
            "question_delta_total": jn["question_delta_total"],
            "question_delta_session": jn["question_delta_session"],
            "last_penalty": jn["last_penalty"],
            "journal_total": jn["journal_total"]}


app.mount("/static", StaticFiles(directory=FRONTEND_DIR, html=True), name="static")


@app.get("/", include_in_schema=False)
def root():
    return FileResponse(os.path.join(FRONTEND_DIR, "index.html"))