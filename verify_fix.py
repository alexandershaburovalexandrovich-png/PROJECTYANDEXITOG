# -*- coding: utf-8 -*-
"""Проверка исправлений на РАБОТАЮЩЕМ сервере (127.0.0.1:8080, патченный app.py/store.py):
1) сообщение об исчерпании попыток выводится (429 + текст);
2) анонимизация при загрузке: принятая работа СОХРАНЯЕТСЯ и обезличивается (ФИО/зачётка вырезаны);
3) сброс окна попыток больше не блокирует студента навсегда (409) — submissions чистятся;
4) математика баллов/критериев после загрузки не сломалась.
"""
import io, os, json, uuid, urllib.request, urllib.error, urllib.parse, zipfile, sqlite3, time, docx
from docx.shared import Pt

ROOT = os.getcwd()
DATA = os.path.join(ROOT, "data")
URL = "http://127.0.0.1:8080"
OUT = []


def log(*a):
    s = " ".join(str(x) for x in a)
    print(s)
    OUT.append(s)


def add_student(ident, fio_short, group, password):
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


def docx_bytes(lines, tnr=True):
    d = docx.Document()
    for txt in lines:
        p = d.add_paragraph(txt)
        if tnr:
            for r in p.runs:
                r.font.name = "Times New Roman"
                r.font.size = Pt(14)
    b = io.BytesIO()
    d.save(b)
    return b.getvalue()


CORRECT_WITH_FIO = ["Министерство науки и высшего образования РФ",
                    "Кафедра интеллектуальных информационных систем УрФУ",
                    "ИнФО УрФУ", "Лабораторная работа №1",
                    "Выполнил: Тестов8 Т.Т.", "Зачетка: РИ-200008", "Екатеринбург 2026"]
CORRECT_NO_FIO = ["Министерство науки и высшего образования РФ",
                  "Кафедра интеллектуальных информационных систем УрФУ",
                  "ИнФО УрФУ", "Лабораторная работа №1", "Екатеринбург 2026"]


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


def post_check(record_book, group, password, fio_short, filename, file_bytes):
    fields = {"fio": record_book, "fio_short": fio_short, "group": group, "password": password}
    req = multipart(fields, {"file": (filename, file_bytes)})
    try:
        with urllib.request.urlopen(req, timeout=90) as resp:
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


add_student("РИ-200008", "Тестов8 Т.Т.", "ПИ-02", "Tp200008x")
rb, group, pw, short = "РИ-200008", "ПИ-02", "Tp200008x", "Тестов8 Т.Т."
key = group.lower() + ":" + rb.lower()

log("== 0. сервер жив:", get_json("/api/health")[1].get("ok"))

log("== 1. СООБЩЕНИЕ ОБ ИСЧЕРПАНИИ ПОПЫТОК (на экран)")
# РИ-200004 уже потратил 3 попытки (final_pass) → 4-я загрузка => 429
with open(os.path.join(DATA, "_tmp_site", "correct_title.docx"), "rb") as f:
    cb = f.read()
code, body = post_check("РИ-200004", "ПИ-02", "Tp200004x", "Тестов4 Т.Т.", "correct_title.docx", cb)
log("POST /api/check (4-я загрузка) HTTP:", code, "| title:", body.get("title"), "| hint:", body.get("hint"))
code, body = get_json("/api/status", {"fio": "РИ-200004", "group": "ПИ-02"})
log("GET /api/status (окно не истекло) HTTP:", code, "| title:", body.get("title"), "| hint:", body.get("hint"))

log("== 2. АНОНИМИЗАЦИЯ при загрузке (принятая работа СОХРАНЯЕТСЯ + ФИО/зачётка вырезаны)")
sub_dir = os.path.join(DATA, "submissions")
before = set(os.listdir(sub_dir)) if os.path.isdir(sub_dir) else set()
code, body = post_check(rb, group, pw, short, "correct_with_fio.docx", docx_bytes(CORRECT_WITH_FIO))
after = set(os.listdir(sub_dir)) if os.path.isdir(sub_dir) else set()
new_files = sorted(after - before)
anon_row = next((r for r in (body.get("checklist") or []) if r["id"] == "anonymization"), {})
log("upload HTTP:", code, "accepted:", body.get("accepted"), "| anon status:", anon_row.get("status"),
    "| anon found:", str(anon_row.get("found"))[:120])
saved_ok = False
anon_ok = False
if new_files:
    p = os.path.join(sub_dir, new_files[-1])
    saved_ok = os.path.exists(p) and os.path.getsize(p) > 0
    try:
        with zipfile.ZipFile(p) as z:
            names = z.namelist()
            xml = z.read("word/document.xml").decode("utf-8", "replace") if "word/document.xml" in names else ""
        anon_ok = "РИ-200008" not in xml and "Тестов8" not in xml
        log("файл сохранён:", p, os.path.getsize(p), "| word/document.xml есть:", "word/document.xml" in names,
            "| РИ-200008 в копии:", "РИ-200008" in xml, "| Тестов8 в копии:", "Тестов8" in xml)
    except Exception as e:
        log("zip read err:", e)
else:
    log("файл НЕ сохранён в data/submissions (дефект не исправлен)")
log("итог анонимизации: сохранён и обезличен:", saved_ok and anon_ok)
# без ФИО в тексте → статус not_found (правдиво), но файл ВСЁ РАВНО сохранён
code, body = post_check(rb, group, pw, short, "correct_no_fio.docx", docx_bytes(CORRECT_NO_FIO))
after2 = set(os.listdir(sub_dir)) if os.path.isdir(sub_dir) else set()
new_files2 = sorted(after2 - before)
anon_row2 = next((r for r in (body.get("checklist") or []) if r["id"] == "anonymization"), {})
log("без-ФИО upload accepted:", body.get("accepted"), "| anon status (ожидается not_found):", anon_row2.get("status"),
    "| файл сохранён:", bool(new_files2))

log("== 3. СБРОС ОКНА: submissions чистятся, 409 навсегда больше нет")
# готовим ключ РИ-999990 с прошлыми сдачами попыток 1-3 и истёкшим окном
add_student("РИ-999990", "Тестов9 Т.Т.", "ПИ-02", "Tp999990x")
key9 = "пи-02:ри-999990"
con = sqlite3.connect(os.path.join(DATA, "journal.sqlite"))
con.execute("DELETE FROM attempts WHERE key=?", (key9,))
con.execute("DELETE FROM submissions WHERE key=?", (key9,))
con.execute("INSERT INTO attempts(key, first_ts, count) VALUES(?,?,3)", (key9, int(time.time() * 1000) - 2 * 3600 * 1000))
con.execute("INSERT INTO submissions(key, attempt, penalty, ts, file_rel, checklist_json) VALUES(?,?,0,0,'','[]')", (key9, 1))
con.commit()
st = {r[0]: r for r in con.execute("SELECT key, attempt FROM submissions WHERE key=?", (key9,)).fetchall()}
from backend.store import Store
st2 = Store()
st2.conn = con
state = st2.attempt_state(key9)
con.commit()
left_rows = con.execute("SELECT COUNT(*) FROM submissions WHERE key=?", (key9,)).fetchone()[0]
log("attempt_state после истёкшего окна:", state, "| submissions осталось:", left_rows)
code, body = post_check("РИ-999990", "ПИ-02", "Tp999990x", "Тестов9 Т.Т.", "correct_no_fio.docx", docx_bytes(CORRECT_NO_FIO))
log("загрузка после сброса окна (раньше был вечный 409): HTTP", code, "accepted", body.get("accepted"))
con.close()

log("== 4. БАЛЛЫ ПО КРИТЕРИЯМ после загрузки (не сломалось)")
code, body = get_json("/api/result", {"fio": rb, "group": group, "password": pw})
if body.get("ok"):
    earned = (body.get("total_earned") or 0) - (body.get("question_earned") or 0)
    anon_earned = next((r["earned"] for r in (body.get("criteria") or []) if r["id"] == "anonymization"), None)
    log("criteria:", [(r["id"], r["status"], r["earned"], r["max"]) for r in (body.get("criteria") or [])])
    log("question_earned:", body.get("question_earned"), "| penalty:", body.get("penalty"), "| total:", body.get("total_earned"),
        "| final:", body.get("final"), "| attempts:", body.get("attempts_used"))
    log("математика final:", body.get("final") == max(0, min(100, (body.get("total_earned") or 0) - (body.get("penalty") or 0))),
        "| анонимизация (applied/not_found → 10, error → 0):", anon_earned)

log("== 5. статус ключа после 3 принятых:", get_json("/api/status", {"fio": "РИ-200004", "group": "ПИ-02"}))

with open(os.path.join(ROOT, "fix_verify_report.txt"), "w", encoding="utf-8") as f:
    f.write("\n".join(OUT))
log("\nОтчёт сохранён: fix_verify_report.txt")