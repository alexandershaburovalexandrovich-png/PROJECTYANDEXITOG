# -*- coding: utf-8 -*-
"""Журнал: SQLite. Всё по анонимному ключу group:number. ФИО не хранится нигде.

Правила:
- каждая ЗАГРУЗКА (успешная и неуспешная) тратит попытку;
- ошибки справочника (not_found/ambiguous), неверный тип/размер/нечитаемый файл
  и 429 «лимит исчерпан» попытку НЕ тратят (проверяются до регистрации);
- окно: фиксированные WINDOW_MINUTES от первой попытки в окне; по истечении сброс;
- штраф: по номеру УСПЕШНОЙ сдачи = PENALTIES[attempt-1] (0, 5, 10).

Плюс баллы за вопросы (п. 3): question_scores — key=group:зачётка (без ФИО),
delta ±5 за вопрос; повторная оценка того же вопроса в той же сессии перезаписывается
(INSERT OR REPLACE) → балл считается один раз, без двойного счёта.
Имена сохранённых файлов — uuid (без исходного имени, где могло быть ФИО).
"""
import json
import os
import re
import sqlite3
import time
import uuid

from . import standards

INVALID_FS = re.compile(r'[\\/:*?"<>|]')


def sanitize_key(key: str) -> str:
    return INVALID_FS.sub("_", key)


SCHEMA = """
CREATE TABLE IF NOT EXISTS attempts (
    key TEXT PRIMARY KEY,
    first_ts INTEGER NOT NULL,
    count INTEGER NOT NULL DEFAULT 0
);
CREATE TABLE IF NOT EXISTS submissions (
    key TEXT NOT NULL,
    attempt INTEGER NOT NULL,
    penalty INTEGER NOT NULL,
    ts INTEGER NOT NULL,
    file_rel TEXT NOT NULL,
    checklist_json TEXT NOT NULL,
    PRIMARY KEY (key, attempt)
);
CREATE TABLE IF NOT EXISTS question_scores (
    key TEXT NOT NULL,
    session_id TEXT NOT NULL,
    question_id TEXT NOT NULL,
    answer_type TEXT NOT NULL DEFAULT 'text',
    correct INTEGER,                -- 1 верно / 0 неверно / NULL проверить вручную
    delta INTEGER NOT NULL DEFAULT 0,
    ts INTEGER NOT NULL,
    answer TEXT NOT NULL DEFAULT '',
    PRIMARY KEY (key, session_id, question_id)
);
"""


class Store:
    def __init__(self, db_path="data/journal.sqlite", submissions_dir="data/submissions", now_func=None):
        self.db_path = db_path
        self.submissions_dir = submissions_dir
        self._now = now_func or (lambda: int(time.time() * 1000))
        os.makedirs(os.path.dirname(db_path) or ".", exist_ok=True)
        os.makedirs(submissions_dir, exist_ok=True)
        self.conn = sqlite3.connect(db_path, check_same_thread=False)
        self.conn.execute("PRAGMA journal_mode=WAL")
        self.conn.executescript(SCHEMA)
        self.conn.commit()

    # --- окно / попытки -------------------------------------------------
    def _window_ms(self):
        return standards.WINDOW_MINUTES * 60 * 1000

    def window_remaining_s(self, first_ts, now):
        return max(0, (first_ts + self._window_ms() - now) // 1000)

    def attempt_state(self, key):
        """Состояние ПРОСМОТРА (попытку не тратит). 'ok' -> следующий номер попытки;
        'exhausted' -> окно ещё не истекло, приём закрыт."""
        now = self._now()
        cur = self.conn.execute("SELECT first_ts, count FROM attempts WHERE key=?", (key,)).fetchone()
        if cur is None:
            return {"state": "ok", "attempt": 1, "left": standards.ATTEMPTS_MAX - 1,
                    "window_expires": now + self._window_ms()}
        first, count = cur
        if now - first >= self._window_ms():
            self.conn.execute("DELETE FROM attempts WHERE key=?", (key,))
            self.conn.execute("DELETE FROM submissions WHERE key=?", (key,))
            self.conn.commit()
            return {"state": "ok", "attempt": 1, "left": standards.ATTEMPTS_MAX - 1,
                    "window_expires": now + self._window_ms()}
        if count >= standards.ATTEMPTS_MAX:
            return {"state": "exhausted", "attempt": count, "left": 0,
                    "window_expires": first + self._window_ms(),
                    "window_remaining": self.window_remaining_s(first, now)}
        return {"state": "ok", "attempt": count + 1, "left": standards.ATTEMPTS_MAX - (count + 1),
                "window_expires": first + self._window_ms(),
                "window_remaining": self.window_remaining_s(first, now)}

    def register_attempt(self, key):
        """ПОТРАТИТЬ попытку: создать/инкрементировать запись (после attempt_state=='ok')."""
        now = self._now()
        cur = self.conn.execute("SELECT first_ts FROM attempts WHERE key=?", (key,)).fetchone()
        if cur is None:
            self.conn.execute("INSERT INTO attempts(key, first_ts, count) VALUES(?,?,1)", (key, now))
        else:
            self.conn.execute("UPDATE attempts SET count=count+1 WHERE key=?", (key,))
        self.conn.commit()

    # --- сдачи -----------------------------------------------------------
    def record_submission(self, key, attempt, penalty, file_rel, checklist):
        self.conn.execute(
            "INSERT OR REPLACE INTO submissions(key,attempt,penalty,ts,file_rel,checklist_json) VALUES(?,?,?,?,?,?)",
            (key, attempt, penalty, self._now(), file_rel, json.dumps(checklist, ensure_ascii=False)))
        self.conn.commit()

    def history(self, key):
        rows = self.conn.execute("SELECT attempt,penalty,ts,file_rel,checklist_json FROM submissions WHERE key=? ORDER BY attempt", (key,)).fetchall()
        return [{"attempt": r[0], "penalty": r[1], "ts": r[2], "file_rel": r[3], "checklist": json.loads(r[4])} for r in rows]

    def submission_path(self, key, ts_ms, original_name):
        ext = os.path.splitext(original_name or "file")[1].lower()
        if ext not in (".docx", ".pdf"):
            ext = ".bin"
        safe = "u" + uuid.uuid4().hex + ext
        return os.path.join(self.submissions_dir, f"{sanitize_key(key)}_{ts_ms}_{safe}")

    # --- баллы за вопросы (п. 3: +5 / -5 из общего, отдельно от штрафа попытки) ---
    def record_question_delta(self, key, session_id, question_id, answer_type="text",
                              correct=None, delta=0, answer=""):
        """Записать оценку ответа на вопрос. Повторная оценка того же вопроса в той же
        сессии перезаписывает строку (INSERT OR REPLACE) — балл за вопрос считается один раз."""
        try:
            self.conn.execute(
                "INSERT OR REPLACE INTO question_scores(key,session_id,question_id,answer_type,correct,delta,ts,answer)"
                " VALUES(?,?,?,?,?,?,?,?)",
                (key, str(session_id), str(question_id), str(answer_type),
                 1 if correct is True else (0 if correct is False else None),
                 int(delta or 0), self._now(), str(answer)[:200]))
            self.conn.commit()
            return True
        except Exception:
            return False

    def question_delta_sum(self, key, session_id=None):
        """Сумма delta по вопросам: по ключу (все сессии) или по конкретной сессии."""
        try:
            if session_id is None:
                row = self.conn.execute("SELECT COALESCE(SUM(delta),0) FROM question_scores WHERE key=?",
                                      (key,)).fetchone()
            else:
                row = self.conn.execute("SELECT COALESCE(SUM(delta),0) FROM question_scores WHERE key=? AND session_id=?",
                                      (key, str(session_id))).fetchone()
            return int(row[0]) if row else 0
        except Exception:
            return 0

    def question_delta_rows(self, key, session_id=None):
        try:
            if session_id is None:
                rows = self.conn.execute("SELECT session_id,question_id,answer_type,correct,delta,ts,answer FROM question_scores WHERE key=? ORDER BY ts", (key,)).fetchall()
            else:
                rows = self.conn.execute("SELECT session_id,question_id,answer_type,correct,delta,ts,answer FROM question_scores WHERE key=? AND session_id=? ORDER BY ts", (key, str(session_id))).fetchall()
            return [{"session_id": r[0], "question_id": r[1], "answer_type": r[2], "correct": r[3], "delta": r[4], "ts": r[5], "answer": r[6]} for r in rows]
        except Exception:
            return []

    def last_penalty(self, key):
        """Штраф последней зарегистрированной попытки (0/5/10), 0 если сдач не было."""
        try:
            row = self.conn.execute("SELECT penalty FROM submissions WHERE key=? ORDER BY attempt DESC LIMIT 1", (key,)).fetchone()
            return int(row[0]) if row else 0
        except Exception:
            return 0

    def journal_note(self, key, session_id=None):
        """Суммарные дельты вопросов (все сессии и опционально одна), последний штраф и
        «зафиксированный итог журнала» = баллы вопросов − штраф последней попытки.
        Базовый балл самой работы (0-100) журанал не хранит — его ставит проверка."""
        try:
            total = self.question_delta_sum(key)
            sess = self.question_delta_sum(key, session_id) if session_id else total
            pen = self.last_penalty(key)
            return {"question_delta_total": total, "question_delta_session": sess,
                    "last_penalty": pen, "journal_total": total - pen}
        except Exception:
            return {"question_delta_total": 0, "question_delta_session": 0, "last_penalty": 0, "journal_total": 0}

    def latest_submission(self, key):
        """Последняя зарегистрированная сдача (или None) — для итоговой таблицы результатов."""
        try:
            row = self.conn.execute(
                "SELECT attempt, penalty, ts, file_rel, checklist_json FROM submissions WHERE key=? ORDER BY attempt DESC LIMIT 1",
                (key,)).fetchone()
            if row is None:
                return None
            return {"attempt": row[0], "penalty": row[1], "ts": row[2], "file_rel": row[3],
                    "checklist": json.loads(row[4])}
        except Exception:
            return None

    def attempt_count(self, key):
        """Сколько попыток ЗАГРУЗКИ потрачено (окно не сбрасывает — колонка count в attempts)."""
        try:
            row = self.conn.execute("SELECT count FROM attempts WHERE key=?", (key,)).fetchone()
            return int(row[0]) if row else 0
        except Exception:
            return 0

    def has_submission_for_attempt(self, key, attempt):
        """Занят ли слот «один файл на попытку»: есть ли принятая сдача для (key, attempt)."""
        try:
            row = self.conn.execute("SELECT 1 FROM submissions WHERE key=? AND attempt=? LIMIT 1", (key, attempt)).fetchone()
            return row is not None
        except Exception:
            return False

    def attempt_scores(self, key, max_total):
        """Оценка каждой попытки 0..100 по сохранённому чек-листу: earned/max*100 (0 — неудачная/без данных)."""
        try:
            rows = self.conn.execute("SELECT attempt, checklist_json FROM submissions WHERE key=? ORDER BY attempt", (key,)).fetchall()
            scores = []
            for attempt, cl_json in rows:
                try:
                    cl = json.loads(cl_json)
                except Exception:
                    cl = []
                earned = 0
                mmax = 0
                for row in cl:
                    status = (row.get("status") or "").lower()
                    cid = row.get("id")
                    mm = next((m for c, _, m in standards.RESULT_CRITERIA if c == cid), 0)
                    mmax += mm
                    if cid == "anonymization" and status in ("ok", "applied", "not_found"):
                        earned += mm
                    elif status == "ok":
                        earned += mm
                    elif status in ("warn", "unknown", "partial"):
                        earned += mm // 2
                scores.append(round(earned / mmax * 100) if mmax > 0 else 0)
            return scores
        except Exception:
            return []

    def avg_score_ceil(self, key, max_total=None):
        """Средний балл по ВСЕМ попыткам (1..3) с округлением вверх (math.ceil). 0 если попыток не было."""
        import math
        scores = self.attempt_scores(key, max_total or standards.RESULT_MAX_TOTAL)
        if not scores:
            return 0
        return math.ceil(sum(scores) / len(scores))

    def correct_answers_count(self, key, session_id=None):
        """Число ответов на блиц-вопросы, помеченных верными (correct=1)."""
        try:
            if session_id is None:
                row = self.conn.execute("SELECT COUNT(*) FROM question_scores WHERE key=? AND correct=1", (key,)).fetchone()
            else:
                row = self.conn.execute("SELECT COUNT(*) FROM question_scores WHERE key=? AND session_id=? AND correct=1",
                                       (key, str(session_id))).fetchone()
            return int(row[0]) if row else 0
        except Exception:
            return 0

    def question_rows(self, key, session_id=None):
        """Все записанные ответы на вопросы (для таблицы в PDF)."""
        return self.question_delta_rows(key, session_id)


def window_expires_iso(ms: int) -> str:
    from datetime import datetime
    return datetime.fromtimestamp(ms / 1000).strftime("%d.%m %H:%M")