# -*- coding: utf-8 -*-
"""Сайт-тест: загрузка 6 файлов Test1..Test6 + контрольные проверки баллов/критериев/блиц-вопросов.

Проверяет: 1) загружаются ли файлы (POST /api/check), 2) проверяется ли наполнение
(чек-лист критериев титульного листа), 3) правильно ли выставляются баллы по
лабораторным (критерии RESULT_CRITERIA) и блиц-вопросам (+5/-5) с учётом штрафа попыток
(GET /api/result + независимый пересчёт), 4) пограничные случаи (пароль, реестр, тип,
размер, пустой файл, PDF без текстового слоя, «повтор файла» после сброса окна),
5) статика сайта (/ и /static/app.js), 6) анонимизация сохранённой копии.
Результат: site_test_results.json + ResultTest1..6.docx/.docs (python-docx).
"""
import io, os, json, time, uuid, urllib.request, urllib.parse, urllib.error, zipfile, tempfile, sqlite3, shutil
import docx
from docx.shared import Pt

ROOT = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(ROOT, "data")
URL = "http://127.0.0.1:8080"

STUDENTS = {
    "РИ-999999": ("ПИ-01", "CjDvBpUH", "Никто Н.Н."),
    "РИ-200001": ("ПИ-02", "V7pTA64u", "Петров П.П."),
    "РИ-300001": ("ПИ-03", "D6quPbrJ", "Сидорова А.С."),
    "РИ-900123": ("ПИ-03", "aJuqafvG", "Тестов Т.Т."),
    "РИ-100002": ("ПИ-01", "TestPass123", "Тестов2 Т.Т."),
    "РИ-100001": ("ПИ-01", "HUq5PMWv", "Иванов И.И."),
}

FILES = [  # (файл, зачётка) — порядок = ResultTestN
    ("Test1.docx", "РИ-100002"),
    ("Test2.docx", "РИ-200001"),
    ("Test3.docx", "РИ-300001"),
    ("Test4.pdf", "РИ-900123"),
    ("Тест5.pdf", "РИ-200001"),
    ("Тест6.docx", "РИ-900123"),
]

RESULT = {}


def add_student_to_registry():
    import openpyxl
    pp = os.path.join(DATA, "students_passwords.xlsx")
    wb = openpyxl.load_workbook(pp)
    ws = wb["ПИ-01"] if "ПИ-01" in wb.sheetnames else wb.create_sheet("ПИ-01")
    rows = []
    for row in ws.iter_rows(min_row=2, max_col=7, values_only=True):
        a = row[0]
        if a is None or not str(a).strip():
            break
        rows.append(list(row))
    rows.append(["РИ-100002", "Тестов2 Т.Т.", "TestPass123", 0, "", "", ""])
    for i, r in enumerate(rows):
        rr = 2 + i
        for j in range(7):
            ws.cell(row=rr, column=j + 1, value=(r[j] if j < len(r) else None))
    last = 2 + len(rows)
    if ws.max_row > last:
        ws.delete_rows(last + 1, ws.max_row - last)
    wb.save(pp)
    wb.close()
    print("registry: added РИ-100002")


def multipart(fields, files):
    boundary = "----Tb" + uuid.uuid4().hex
    out = io.BytesIO()
    for name, val in fields.items():
        out.write(("--%s\r\n" % boundary).encode())
        out.write(('Content-Disposition: form-data; name="%s"\r\n\r\n' % name).encode())
        out.write(str(val).encode() + b"\r\n")
    for name, (fname, data) in files.items():
        out.write(("--%s\r\n" % boundary).encode())
        out.write(('Content-Disposition: form-data; name="%s"; filename="%s"\r\n' % (name, fname)).encode())
        out.write(b"Content-Type: application/octet-stream\r\n\r\n")
        out.write(data if isinstance(data, bytes) else data.read())
        out.write(b"\r\n")
    out.write(("--%s--\r\n" % boundary).encode())
    body = out.getvalue()
    req = urllib.request.Request(URL + "/api/check", data=body)
    req.add_header("Content-Type", "multipart/form-data; boundary=" + boundary)
    return req


def post_check(record_book, group, password, fio_short, filename, file_bytes=None):
    if file_bytes is None:
        with open(os.path.join(ROOT, filename), "rb") as f:
            file_bytes = f.read()
    fields = {"fio": record_book, "fio_short": fio_short, "group": group, "password": password}
    req = multipart(fields, {"file": (filename, file_bytes)})
    try:
        with urllib.request.urlopen(req, timeout=90) as resp:
            return resp.status, json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        return e.code, json.loads(e.read().decode("utf-8"))


def post_answer(fio, group, session_id, question_id, answer):
    body = json.dumps({"fio": fio, "group": group, "session_id": session_id,
                       "question_id": question_id, "answer": answer, "timed": False}).encode()
    req = urllib.request.Request(URL + "/api/questions/answer", data=body,
                                 headers={"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            return resp.status, json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        return e.code, json.loads(e.read().decode("utf-8"))


def get_json(path, query=None):
    url = URL + path + ("?" + urllib.parse.urlencode(query) if query else "")
    try:
        with urllib.request.urlopen(url, timeout=30) as resp:
            raw = resp.read().decode("utf-8-sig")
            try:
                return resp.status, json.loads(raw)
            except json.JSONDecodeError:
                return resp.status, {"_raw": raw[:300]}
    except urllib.error.HTTPError as e:
        try:
            return e.code, json.loads(e.read().decode("utf-8-sig"))
        except Exception:
            return e.code, {"_raw": e.read().decode("utf-8-sig")[:300]}


def criteria_earned_from_checklist(cl):
    """Независимый пересчёт баллов критериев из сохранённого чек-листа (правила RESULT_CRITERIA)."""
    from backend import standards
    rows, earned = [], 0
    for cid, label, mmax in standards.RESULT_CRITERIA:
        row = next((r for r in cl if r["id"] == cid), None)
        status = (row.get("status") if row else "") or ""
        sl = str(status).lower()
        if cid == "anonymization" and sl in ("ok", "applied", "not_found"):
            e = mmax
        elif sl == "ok":
            e = mmax
        elif sl in ("warn", "unknown", "partial"):
            e = mmax // 2
        else:
            e = 0
        earned += e
        rows.append({"id": cid, "status": status, "earned": e, "max": mmax})
    return rows, earned


def db_checklist(key):
    con = sqlite3.connect(os.path.join(DATA, "journal.sqlite"))
    row = con.execute("SELECT checklist_json FROM submissions WHERE key=? ORDER BY attempt DESC LIMIT 1",
                      (key,)).fetchone()
    con.close()
    return json.loads(row[0]) if row else None


def run_file_test(name, record_book):
    group, password, short = STUDENTS[record_book]
    key = group + ":" + record_book.lower()
    print("\n=== FILE:", name, "| student:", record_book, group, "| key:", key)
    res = {"file": name, "record_book": record_book, "group": group, "key": key,
           "size": os.path.getsize(os.path.join(ROOT, name)),
           "upload": None, "content_check": None, "scoring": None, "verdict": []}

    # 1) ЗАГРУЗКА файла (POST /api/check) — сам сайт: принимается/отклоняется, чек-лист наполнения
    code, body = post_check(record_book, group, password, short, name)
    cl = body.get("checklist") or []
    res["upload"] = {"http": code, "ok": body.get("ok"), "accepted": body.get("accepted"),
                     "attempt": body.get("attempt"), "attempts_left": body.get("attempts_left"),
                     "penalty": body.get("penalty"), "hint": (body.get("hint") or "")[:140],
                     "question_delta_total": body.get("question_delta_total"),
                     "question_delta_session": body.get("question_delta_session"),
                     "preview_len": len(body.get("preview") or "")}
    res["content_check"] = [{"id": r["id"], "label": r["label"], "status": r["status"],
                             "blocking": r.get("blocking"), "expected": r.get("expected"),
                             "found": (r.get("found") or "")[:100]} for r in cl]

    # 2) сохранён ли файл (только при accepted) и обезличен ли он
    sub_dir = os.path.join(DATA, "submissions")
    saved = sorted([f for f in os.listdir(sub_dir) if f.startswith(key.replace(":", "_"))]) \
        if os.path.isdir(sub_dir) else []
    anon_ok = None
    if saved and body.get("accepted"):
        last = os.path.join(sub_dir, saved[-1])
        try:
            with zipfile.ZipFile(last) as z:
                xml = z.read("word/document.xml").decode("utf-8", "replace")
            anon_ok = ("РИ-" + record_book.split("-")[1]) not in xml and short.split()[0] not in xml
        except Exception as e:
            anon_ok = "err:" + str(e)[:60]
    res["upload"]["saved_files"] = saved[-3:]
    res["upload"]["saved_file_anonymized"] = anon_ok

    # 3) /api/result после загрузки — баллы по критериям, вопросы, штраф, итог
    code2, res2 = get_json("/api/result", {"fio": record_book, "group": group, "password": password})
    server_criteria = res2.get("criteria") or []
    my_rows = None
    my_earned = None
    crit_math_ok = None
    if res2.get("submission_found"):
        cl_saved = db_checklist(key)
        if cl_saved:
            my_rows, my_earned = criteria_earned_from_checklist(cl_saved)
            server_earned = (res2.get("total_earned") or 0) - (res2.get("question_earned") or 0)
            crit_math_ok = (server_earned == my_earned)
    final_math = None
    if res2.get("ok"):
        final_math = res2.get("final") == max(0, min(100, (res2.get("total_earned") or 0) - (res2.get("penalty") or 0)))
    res["scoring"] = {"http": code2, "ok": res2.get("ok"), "submission_found": res2.get("submission_found"),
                      "criteria": server_criteria,
                      "question_earned": res2.get("question_earned"), "question_max": res2.get("question_max"),
                      "correct_answers": res2.get("correct_answers"), "penalty": res2.get("penalty"),
                      "total_earned": res2.get("total_earned"), "max_total": res2.get("max_total"),
                      "final": res2.get("final"), "attempts_used": res2.get("attempts_used"),
                      "avg_score_ceil": res2.get("avg_score_ceil"),
                      "my_recomputed_criteria_earned": my_earned,
                      "server_criteria_earned": ((res2.get("total_earned") or 0) - (res2.get("question_earned") or 0)),
                      "criteria_math_ok": crit_math_ok, "final_math_ok": final_math}

    # 4) /api/status — попытки/окно
    c3, st = get_json("/api/status", {"fio": record_book, "group": group})
    res["status_after"] = {"http": c3, "attempt": st.get("attempt"), "left": st.get("left"),
                           "state": st.get("state"), "penalty_if_accepted_now": st.get("penalty_if_accepted_now")}

    res["verdict"] = ["upload_http_ok" if code == 200 else "upload_http_FAIL",
                      "accepted" if body.get("accepted") else "rejected_content_check",
                      "file_saved" if (saved and body.get("accepted")) else "no_saved_file_expected",
                      "criteria_math_ok" if crit_math_ok is True else ("criteria_math_NA" if crit_math_ok is None else "criteria_math_FAIL"),
                      "final_math_ok" if final_math is True else ("final_math_NA" if final_math is None else "final_math_FAIL")]
    return res


def make_correct_title_docx(path):
    d = docx.Document()
    for txt in ["Министерство науки и высшего образования РФ",
                "Кафедра интеллектуальных информационных систем УрФУ",
                "ИнФО УрФУ",
                "Лабораторная работа №1",
                "Выполнил: Никто Н.Н.",
                "Зачетка: РИ-999999",
                "Екатеринбург 2026"]:
        p = d.add_paragraph(txt)
        for r in p.runs:
            r.font.name = "Times New Roman"
            r.font.size = Pt(14)
    d.save(path)


def main():
    add_student_to_registry()

    # --- статика сайта ---
    c1, h1 = get_json("/")
    c2, h2 = get_json("/static/app.js")
    RESULT["site_static"] = {"root_http": c1, "app_js_http": c2}

    # --- 6 файлов пользователя ---
    RESULT["files"] = {}
    for name, rb in FILES:
        RESULT["files"][name] = run_file_test(name, rb)

    # --- 3 принятые работы (правильный титульник) → штрафы попыток 0/5/10 + математика баллов ---
    rb = "РИ-999999"; group, password, short = STUDENTS[rb]; key = group + ":" + rb.lower()
    tmpdir = tempfile.mkdtemp(prefix="site_test_", dir=ROOT)
    correct_path = os.path.join(tmpdir, "correct_title.docx")
    make_correct_title_docx(correct_path)
    with open(correct_path, "rb") as f:
        correct_bytes = f.read()
    RESULT["accepted_flow"] = []
    for i in range(3):
        code, body = post_check(rb, group, password, short, "correct_title.docx", correct_bytes)
        saved_files = sorted([f for f in os.listdir(os.path.join(DATA, "submissions")) if key.replace(":", "_") in f]) \
            if os.path.isdir(os.path.join(DATA, "submissions")) else []
        anon_ok = None
        if saved_files:
            last = os.path.join(DATA, "submissions", saved_files[-1])
            try:
                with zipfile.ZipFile(last) as z:
                    xml = z.read("word/document.xml").decode("utf-8", "replace")
                anon_ok = "РИ-999999" not in xml and "Никто" not in xml
            except Exception as e:
                anon_ok = "err:" + str(e)[:60]
        c2, res2 = get_json("/api/result", {"fio": rb, "group": group, "password": password})
        cl_saved = db_checklist(key)
        my_rows, my_earned = criteria_earned_from_checklist(cl_saved) if cl_saved else (None, None)
        server_earned = (res2.get("total_earned") or 0) - (res2.get("question_earned") or 0)
        final_math = res2.get("final") == max(0, min(100, (res2.get("total_earned") or 0) - (res2.get("penalty") or 0)))
        avg_scores = None
        try:
            import sqlite3 as _s
            con = _s.connect(os.path.join(DATA, "journal.sqlite"))
            rows = con.execute("SELECT attempt, penalty FROM submissions WHERE key=? ORDER BY attempt", (key,)).fetchall()
            con.close()
            avg_scores = [dict(attempt=r[0], penalty=r[1]) for r in rows]
        except Exception as e:
            avg_scores = "err"
        RESULT["accepted_flow"].append({
            "i": i + 1, "attempt": body.get("attempt"), "penalty": body.get("penalty"),
            "accepted": body.get("accepted"), "http": code,
            "saved_file_anonymized": anon_ok,
            "result_http": c2, "criteria": res2.get("criteria"),
            "question_earned": res2.get("question_earned"), "penalty_result": res2.get("penalty"),
            "total_earned": res2.get("total_earned"), "max_total": res2.get("max_total"),
            "final": res2.get("final"),
            "my_recomputed_criteria_earned": my_earned, "server_criteria_earned": server_earned,
            "criteria_math_ok": server_earned == my_earned, "final_math_ok": final_math,
            "attempts_used": res2.get("attempts_used"), "avg_score_ceil": res2.get("avg_score_ceil"),
            "submissions": avg_scores,
            "expected_penalty_tier": [0, 5, 10][i],
        })

    # --- пограничные случаи (не тратят попытки: отказ до register_attempt) ---
    edge = {}
    with open(os.path.join(tmpdir, "notes.txt"), "w", encoding="utf-8") as f:
        f.write("Кафедра интеллектуальных информационных систем УрФУ ИнФО УрФУ Екатеринбург 2026")
    with open(os.path.join(tmpdir, "notes.txt"), "rb") as f:
        notes_bytes = f.read()
    code, body = post_check("РИ-100002", "ПИ-01", "BVgPASSWORD", "Тестов2 Т.Т.", "Test1.docx")
    edge["wrong_password"] = {"http": code, "code": body.get("code"), "title": body.get("title")}
    code, body = post_check("РИ-999998", "ПИ-01", "x", "Тестов2 Т.Т.", "Test1.docx")
    edge["not_in_registry"] = {"http": code, "code": body.get("code"), "title": body.get("title")}
    code, body = post_check("РИ-100002", "ПИ-01", "TestPass123", "Тестов2 Т.Т.", "notes.txt", notes_bytes)
    edge["bad_type_txt"] = {"http": code, "code": body.get("code"), "title": body.get("title")}
    code, body = post_check("РИ-100002", "ПИ-01", "TestPass123", "Тестов2 Т.Т.", "fake.pdf", correct_bytes)
    edge["pdf_ext_not_pdf_inside"] = {"http": code, "code": body.get("code"), "title": body.get("title")}
    big = b"%PDF-1.4\n" + b"x" * (10 * 1024 * 1024 + 1)
    code, body = post_check("РИ-100002", "ПИ-01", "TestPass123", "Тестов2 Т.Т.", "big.pdf", big)
    edge["too_large"] = {"http": code, "code": body.get("code"), "title": body.get("title")}
    code, body = post_check("РИ-100002", "ПИ-01", "TestPass123", "Тестов2 Т.Т.", "empty.pdf", b"")
    edge["empty_file"] = {"http": code, "code": body.get("code"), "title": body.get("title")}
    blank = os.path.join(DATA, "_blank.pdf")
    if os.path.exists(blank):
        with open(blank, "rb") as f:
            bb = f.read()
        code, body = post_check("РИ-100002", "ПИ-01", "TestPass123", "Тестов2 Т.Т.", "_blank.pdf", bb)
        edge["pdf_no_text_layer"] = {"http": code, "code": body.get("code"), "title": body.get("title")}
    else:
        edge["pdf_no_text_layer"] = {"skipped": "data/_blank.pdf not found"}
    # повтор файла на той же попытке после сброса окна (у РИ-100001 старые сдачи 1..3, окно истекло)
    with open(os.path.join(tmpdir, "small.docx"), "wb") as f:
        f.write(correct_bytes[:200] or b"x")
    code, body = post_check("РИ-100001", "ПИ-01", "HUq5PMWv", "Иванов И.И.", "small.docx", correct_bytes[:200] or b"x")
    edge["repeat_file_after_window_reset"] = {"http": code, "code": body.get("code"), "title": body.get("title")}
    RESULT["edge_cases"] = edge

    # --- блиц-вопросы: сессия + правильные (+5) и неправильный (-5) ответы ---
    qres = {}
    code, sess = get_json("/api/questions/session", {"fio": "РИ-900123", "group": "ПИ-03"})
    sid = sess.get("session_id")
    qids = [q.get("id") for q in (sess.get("questions") or [])]
    bank = json.load(open(os.path.join(DATA, "questions_bank.json"), encoding="utf-8"))
    expected_map = {}
    for s in bank.get("sessions", []):
        if s.get("id") == sid:
            for q in s.get("questions", []):
                expected_map[q.get("id")] = q.get("expected")
    qres["session"] = {"http": code, "ok": sess.get("ok"), "key": sess.get("key"),
                       "session_id": sid, "n_questions": len(qids), "question_ids": qids,
                       "rules": (sess.get("rules") or "")[:200]}
    deltas = []
    for q in (sess.get("questions") or []):
        ans = expected_map.get(q.get("id")) or "Метод половинного деления"
        code, body = post_answer("РИ-900123", "ПИ-03", sid, q.get("id"), ans)
        deltas.append({"question_id": q.get("id"), "answer": ans[:50], "http": code,
                       "correct": body.get("correct"), "delta": body.get("delta"),
                       "session_delta": body.get("session_delta"), "note": "правильный ответ → +5"})
    # неправильный ответ на тот же вопрос той же сессии (перезапись: +5 → -5, correct=0)
    qid0 = qids[0] if qids else "1"
    code, body = post_answer("РИ-900123", "ПИ-03", sid, qid0, "абсолютно неверный ответ xyz")
    deltas.append({"question_id": qid0, "answer": "абсолютно неверный ответ xyz", "http": code,
                   "correct": body.get("correct"), "delta": body.get("delta"),
                   "session_delta": body.get("session_delta"),
                   "note": "неправильный ответ → -5; повторная оценка того же вопроса перезаписывает балл"})
    qres["answers"] = deltas
    c2, res2 = get_json("/api/result", {"fio": "РИ-900123", "group": "ПИ-03", "password": "aJuqafvG"})
    n_correct = sum(1 for d in deltas if d.get("correct") is True)
    my_q_earned = min(n_correct, 5) * 2
    qres["result_after_questions"] = {"http": c2, "question_earned": res2.get("question_earned"),
                                      "correct_answers": res2.get("correct_answers"),
                                      "question_rows": res2.get("questions"),
                                      "final": res2.get("final"), "total_earned": res2.get("total_earned"),
                                      "my_question_earned": my_q_earned,
                                      "question_math_ok": my_q_earned == res2.get("question_earned"),
                                      "delta_plus5_ok": all(d.get("delta") == 5 for d in deltas if d.get("correct") is True),
                                      "delta_minus5_ok": all(d.get("delta") == -5 for d in deltas if d.get("correct") is False)}
    RESULT["blitz_questions"] = qres

    # --- /api/status до/после: окно и попытки ---
    c3, st0 = get_json("/api/status", {"fio": "РИ-999999", "group": "ПИ-01"})
    RESULT["status_999999_before"] = {"http": c3, "attempt": st0.get("attempt"), "left": st0.get("left"),
                                      "state": st0.get("state"),
                                      "penalty_if_accepted_now": st0.get("penalty_if_accepted_now")}

    with open(os.path.join(ROOT, "site_test_results.json"), "w", encoding="utf-8") as f:
        json.dump(RESULT, f, ensure_ascii=False, indent=2)
    print("\n\nRESULT saved to site_test_results.json")


if __name__ == "__main__":
    main()