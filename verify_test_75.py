# -*- coding: utf-8 -*-
import io, os, json, uuid, urllib.request, urllib.error, urllib.parse, zipfile, sqlite3, docx
from docx.shared import Pt

ROOT = os.getcwd()
DATA = os.path.join(ROOT, "data")
URL = "http://127.0.0.1:8080"
OUT = []

def log(*a):
    s = " ".join(str(x) for x in a)
    print(s); OUT.append(s)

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
    wb.save(pp); wb.close()
    log("реестр: добавлен", ident)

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

rb, group, pw, short = "РИ-300001", "ПИ-03", "D6quPbrJ", "Сидорова А.С."
key = group.lower() + ":" + rb.lower()

code, body = get_json("/api/health")
log("сервер:", code, body.get("ok"))

path = os.path.join(ROOT, "Тест_75процентов.docx")
with open(path, "rb") as f:
    docx_bytes = f.read()
log("файл:", os.path.getsize(path), "байт")

code, body = post_check(rb, group, pw, short, "Тест_75процентов.docx", docx_bytes)
log("POST /api/check:", code, "accepted:", body.get("accepted"))

anon = next((r for r in (body.get("checklist") or []) if r["id"] == "anonymization"), {})
crit = [(r["id"], r["status"], r.get("earned"), r.get("max")) for r in (body.get("checklist") or [])]
log("checklist:", crit, "| anon:", anon.get("status"))

sub_dir = os.path.join(DATA, "submissions")
saved = [f for f in os.listdir(sub_dir) if "ри-300002" in f] if os.path.isdir(sub_dir) else []
anon_ok = None
if saved:
    p = os.path.join(sub_dir, sorted(saved)[-1])
    try:
        with zipfile.ZipFile(p) as z:
            xml = z.read("word/document.xml").decode("utf-8", "replace")
        anon_ok = "РИ-300002" not in xml and "Тестов5" not in xml
        log("сохранён+обезличен:", os.path.basename(p), os.path.getsize(p), "байт | РИ-300002 в копии:", "РИ-300002" in xml, "| Тестов5 в копии:", "Тестов5" in xml)
    except Exception as e:
        log("zip err:", e)
else:
    log("файл НЕ сохранён в data/submissions")

c2, res2 = get_json("/api/result", {"fio": rb, "group": group, "password": pw})
if res2.get("ok"):
    earned = (res2.get("total_earned") or 0)
    q = res2.get("question_earned") or 0
    pen = res2.get("penalty") or 0
    final = res2.get("final")
    pct80 = round(earned / 80 * 100, 1) if earned else 0
    log("/api/result: критерии " + str(earned) + "/80 = " + str(pct80) + "% от максимума | вопросы " + str(q) +
        " | штраф " + str(pen) + " | ИТОГ " + str(final) + "/100" + " | попытка " + str(res2.get("attempts_used")))
    log(">=75% от максимума 80 (без блица):", pct80 >= 75, "| итог >=75 на шкале 100 при 3 верных блицах:",
        (earned + 6 - pen) >= 75)
else:
    log("/api/result error:", res2)

con = sqlite3.connect(os.path.join(DATA, "journal.sqlite"))
rows = con.execute("SELECT attempt, penalty FROM submissions WHERE key=? ORDER BY attempt", (key,)).fetchall()
con.close()
log("сдачи в журнале:", rows)

with open(os.path.join(ROOT, "test_75_verify.txt"), "w", encoding="utf-8") as f:
    f.write("\n".join(OUT))
log("\nОтчёт: test_75_verify.txt")