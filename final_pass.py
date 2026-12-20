# -*- coding: utf-8 -*-
"""Финальный проход: 3 принятые работы на свежем ключе (штрафы 0/5/10 + математика баллов),
блиц-вопросы с ПРАВИЛЬНЫМИ ответами (+5) и неправильным (-5), анонимизатор напрямую,
проверка сохранения файла при приёме. Объединяет всё в site_test_results.json.
"""
import io, os, json, uuid, urllib.request, urllib.error, zipfile, sqlite3, traceback, docx
from docx.shared import Pt

ROOT = os.getcwd()
DATA = os.path.join(ROOT, "data")
URL = "http://127.0.0.1:8080"
RESULT = json.load(open(os.path.join(ROOT, "site_test_results.json"), encoding="utf-8"))


def add_student(ident, fio_short, group="ПИ-02", password="Tp200004x"):
    import openpyxl
    pp = os.path.join(DATA, "students_passwords.xlsx")
    wb = openpyxl.load_workbook(pp)
    ws = wb[group] if group in wb.sheetnames else wb.create_sheet(group)
    rows = []
    for row in ws.iter_rows(min_row=2, max_col=7, values_only=True):
        a = row[0]
        if a is None or not str(a).strip():
            break
        rows.append(list(row))
    rows.append([ident, fio_short, password, 0, "", "", ""])
    for i, r in enumerate(rows):
        rr = 2 + i
        for j in range(7):
            ws.cell(row=rr, column=j + 1, value=(r[j] if j < len(r) else None))
    last = 2 + len(rows)
    if ws.max_row > last:
        ws.delete_rows(last + 1, ws.max_row - last)
    wb.save(pp)
    wb.close()
    print("registry: added", ident)


def multipart(fields, files):
    boundary = "----Tb" + uuid.uuid4().hex
    out = io.BytesIO()
    for name, val in fields.items():
        out.write(("--%s\r\n" % boundary).encode())
        out.write(('Content-Disposition: form-data; name="' + name + '"\r\n\r\n').encode())
        out.write(str(val).encode() + b"\r\n")
    for name, (fname, data) in files.items():
        out.write(("--%s\r\n" % boundary).encode())
        out.write(('Content-Disposition: form-data; name="' + name + '"; filename="' + fname + '"\r\n').encode())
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
            return resp.status, json.loads(resp.read().decode("utf-8-sig"))
    except urllib.error.HTTPError as e:
        return e.code, json.loads(e.read().decode("utf-8-sig"))


def post_answer(fio, group, session_id, question_id, answer):
    body = json.dumps({"fio": fio, "group": group, "session_id": session_id,
                       "question_id": question_id, "answer": answer, "timed": False}).encode()
    req = urllib.request.Request(URL + "/api/questions/answer", data=body,
                                 headers={"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            return resp.status, json.loads(resp.read().decode("utf-8-sig"))
    except urllib.error.HTTPError as e:
        return e.code, json.loads(e.read().decode("utf-8-sig"))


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


def make_correct_docx(path):
    d = docx.Document()
    for txt in ["Министерство науки и высшего образования РФ",
                "Кафедра интеллектуальных информационных систем УрФУ",
                "ИнФО УрФУ", "Лабораторная работа №1",
                "Выполнил: Тестов4 Т.Т.", "Зачетка: РИ-200004", "Екатеринбург 2026"]:
        p = d.add_paragraph(txt)
        for r in p.runs:
            r.font.name = "Times New Roman"
            r.font.size = Pt(14)
    d.save(path)


def criteria_earned(cl):
    from backend import standards
    earned = 0
    for cid, label, mmax in standards.RESULT_CRITERIA:
        row = next((r for r in cl if r["id"] == cid), None)
        status = (row.get("status") if row else "") or ""
        sl = str(status).lower()
        if cid == "anonymization" and sl in ("ok", "applied", "not_found"):
            earned += mmax
        elif sl == "ok":
            earned += mmax
        elif sl in ("warn", "unknown", "partial"):
            earned += mmax // 2
    return earned


# ============ 1) свежий студент, правильный титульник х3 (штрафы 0/5/10) ============
add_student("РИ-200004", "Тестов4 Т.Т.", "ПИ-02", "Tp200004x")
rb, group, pw, short = "РИ-200004", "ПИ-02", "Tp200004x", "Тестов4 Т.Т."
tmpdir = os.path.join(DATA, "_tmp_site")
os.makedirs(tmpdir, exist_ok=True)
correct_path = os.path.join(tmpdir, "correct_title.docx")
make_correct_docx(correct_path)
with open(correct_path, "rb") as f:
    correct_bytes = f.read()

ac_flow = []
for i in range(3):
    code, body = post_check(rb, group, pw, short, "correct_title.docx", correct_bytes)
    c2, res2 = get_json("/api/result", {"fio": rb, "group": group, "password": pw})
    key = group.lower() + ":" + rb.lower()
    con = sqlite3.connect(os.path.join(DATA, "journal.sqlite"))
    rows = con.execute("SELECT attempt, penalty FROM submissions WHERE key=? ORDER BY attempt", (key,)).fetchall()
    cl_saved = None
    r = con.execute("SELECT checklist_json FROM submissions WHERE key=? ORDER BY attempt DESC LIMIT 1", (key,)).fetchone()
    if r:
        cl_saved = json.loads(r[0])
    con.close()
    saved_files = [f for f in os.listdir(os.path.join(DATA, "submissions")) if "ри-200004" in f] if os.path.isdir(os.path.join(DATA, "submissions")) else []
    my_earned = criteria_earned(cl_saved) if cl_saved else None
    server_earned = (res2.get("total_earned") or 0) - (res2.get("question_earned") or 0)
    ac_flow.append({
        "i": i + 1, "attempt": body.get("attempt"), "penalty": body.get("penalty"),
        "accepted": body.get("accepted"), "http": code,
        "anon_status": (next((r for r in (body.get("checklist") or []) if r["id"] == "anonymization"), {})).get("status"),
        "file_saved_to_disk": bool(saved_files),
        "saved_files": saved_files,
        "result_http": c2, "criteria": res2.get("criteria"),
        "question_earned": res2.get("question_earned"), "penalty_result": res2.get("penalty"),
        "total_earned": res2.get("total_earned"), "max_total": res2.get("max_total"),
        "final": res2.get("final"), "attempts_used": res2.get("attempts_used"),
        "avg_score_ceil": res2.get("avg_score_ceil"),
        "my_recomputed_criteria_earned": my_earned, "server_criteria_earned": server_earned,
        "criteria_math_ok": server_earned == my_earned,
        "final_math_ok": res2.get("final") == max(0, min(100, (res2.get("total_earned") or 0) - (res2.get("penalty") or 0))),
        "expected_penalty_tier": [0, 5, 10][i],
        "penalty_tier_ok": body.get("penalty") == [0, 5, 10][i],
        "submissions": [dict(attempt=r[0], penalty=r[1]) for r in rows],
    })
RESULT["accepted_flow"] = ac_flow

# анонимизатор напрямую (строка short вместо кортежа) — модуль работает
try:
    from backend.anonymizer import anonymize
    st = anonymize(correct_path, os.path.join(DATA, "_tmp_anon_check.docx"), "РИ-200004", "Тестов4 Т.Т.", 1, ".docx")
    with zipfile.ZipFile(os.path.join(DATA, "_tmp_anon_check.docx")) as z:
        xml = z.read("word/document.xml").decode("utf-8", "replace")
    RESULT["anonymizer_module"] = {"status": st["status"], "dst_written": os.path.exists(os.path.join(DATA, "_tmp_anon_check.docx")),
                                   "record_book_absent_in_copy": "РИ-200004" not in xml,
                                   "fio_short_absent_in_copy": "Тестов4" not in xml}
except Exception as e:
    RESULT["anonymizer_module"] = {"error": repr(e)}

# ============ 2) блиц с правильными ответами (+5) и неправильным (-5) ============
bank = json.load(open(os.path.join(DATA, "questions_bank.json"), encoding="utf-8"))
text2expected = {}
for q in bank.get("bank", []) + bank.get("generated", []):
    if q.get("question") and q.get("expected"):
        text2expected[q["question"]] = q["expected"]

code, sess = get_json("/api/questions/session", {"fio": "РИ-200003", "group": "ПИ-02"})
sid = sess.get("session_id")
qids_text = {q.get("id"): q.get("question") for q in (sess.get("questions") or [])}
deltas = []
for q in sess.get("questions") or []:
    exp = text2expected.get(q.get("question") or "", "Метод половинного деления")
    code, body = post_answer("РИ-200003", "ПИ-02", sid, q.get("id"), exp)
    deltas.append({"question_id": q.get("id"), "question_text": (q.get("question") or "")[:70],
                   "expected_sent": exp[:60], "http": code, "correct": body.get("correct"),
                   "delta": body.get("delta"), "session_delta": body.get("session_delta"),
                   "note": "правильный ответ (точный текст эталона) → +5"})
# неправильный ответ на первый вопрос той же сессии → -5 с перезаписью
qid0 = (sess.get("questions") or [{}])[0].get("id")
code, body = post_answer("РИ-200003", "ПИ-02", sid, qid0, "абсолютно неверный ответ xyz")
deltas.append({"question_id": qid0, "question_text": "", "expected_sent": "абсолютно неверный ответ xyz",
               "http": code, "correct": body.get("correct"), "delta": body.get("delta"),
               "session_delta": body.get("session_delta"),
               "note": "неправильный ответ → -5; повторная оценка того же вопроса перезаписывает +5 на -5"})
# слишком длинный ответ (>60 символов) — проверка ограничителя
long_ans = "а" * 100
qid1 = (sess.get("questions") or [{}])[1].get("id") if len(sess.get("questions") or []) > 1 else qid0
code, body = post_answer("РИ-200003", "ПИ-02", sid, qid1, long_ans)
deltas.append({"question_id": qid1, "expected_sent": long_ans[:40] + "...",
               "http": code, "correct": body.get("correct"), "delta": body.get("delta"),
               "session_delta": body.get("session_delta"),
               "note": "ответ длиннее 60 символов → проверка ограничителя длины"})
c2, res2 = get_json("/api/result", {"fio": "РИ-200003", "group": "ПИ-02", "password": "Tp200003x"})
n_correct_total = sum(1 for d in deltas if d.get("correct") is True)
my_q = min(n_correct_total, 5) * 2
RESULT["blitz_questions"] = {
    "session": {"http": code, "ok": sess.get("ok"), "key": sess.get("key"), "session_id": sid,
                "n_questions": len(sess.get("questions") or []),
                "question_ids": list(qids_text.keys()), "rules": (sess.get("rules") or "")[:200]},
    "answers": deltas,
    "result_after_questions": {"http": c2, "question_earned": res2.get("question_earned"),
                               "correct_answers": res2.get("correct_answers"),
                               "question_rows": res2.get("questions"),
                               "final": res2.get("final"), "total_earned": res2.get("total_earned"),
                               "my_question_earned": my_q,
                               "question_math_ok": my_q == res2.get("question_earned"),
                               "question_max_10_ok": (res2.get("question_earned") or 0) <= 10,
                               "delta_plus5_ok": all(d.get("delta") == 5 for d in deltas if d.get("correct") is True),
                               "delta_minus5_ok": all(d.get("delta") == -5 for d in deltas if d.get("correct") is False)},
    "needed": "блиц: правильный +5 / неправильный -5 из общего балла; в итоговой таблице min(верных,5)*2, потолок 10",
}

with open(os.path.join(ROOT, "site_test_results.json"), "w", encoding="utf-8") as f:
    json.dump(RESULT, f, ensure_ascii=False, indent=2)
print("FINAL RESULT saved.")
print(json.dumps(RESULT.get("accepted_flow"), ensure_ascii=False)[:1800])
print(json.dumps(RESULT.get("anonymizer_module"), ensure_ascii=False))
print(json.dumps(RESULT.get("blitz_questions", {}).get("answers"), ensure_ascii=False)[:1600])
print("blitz math:", RESULT.get("blitz_questions", {}).get("result_after_questions"))