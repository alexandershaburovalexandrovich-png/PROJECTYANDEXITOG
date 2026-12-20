# -*- coding: utf-8 -*-
import io, os, json, uuid, urllib.request, urllib.error, zipfile, sqlite3, docx
from docx.shared import Pt

ROOT = os.getcwd()
URL = "http://127.0.0.1:8080"

# добавить свежего студента в реестр
import openpyxl
pp = os.path.join(ROOT, "data", "students_passwords.xlsx")
wb = openpyxl.load_workbook(pp)
ws = wb["ПИ-02"]
rows = []
for row in ws.iter_rows(min_row=2, max_col=7, values_only=True):
    a = row[0]
    if a is None or not str(a).strip():
        break
    rows.append(list(row))
rows.append(["РИ-200003", "Тестов3 Т.Т.", "Tp200003x", 0, "", "", ""])
for i, r in enumerate(rows):
    rr = 2 + i
    for j in range(7):
        ws.cell(row=rr, column=j + 1, value=(r[j] if j < len(r) else None))
last = 2 + len(rows)
if ws.max_row > last:
    ws.delete_rows(last + 1, ws.max_row - last)
wb.save(pp)
wb.close()
print("added РИ-200003")

d = docx.Document()
for txt in ["Министерство науки и высшего образования РФ",
            "Кафедра интеллектуальных информационных систем УрФУ",
            "ИнФО УрФУ", "Лабораторная работа №1",
            "Выполнил: Никто Н.Н.", "Зачетка: РИ-999999", "Екатеринбург 2026"]:
    p = d.add_paragraph(txt)
    for r in p.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(14)
src = os.path.join(ROOT, "data", "_tmp_upload_test.docx")
d.save(src)
data = open(src, "rb").read()

boundary = "----Tb" + uuid.uuid4().hex
out = io.BytesIO()
fields = {"fio": "РИ-200003", "fio_short": "Тестов3 Т.Т.", "group": "ПИ-02", "password": "Tp200003x"}
for name, val in fields.items():
    out.write(("--%s\r\n" % boundary).encode())
    out.write(('Content-Disposition: form-data; name="' + name + '"\r\n\r\n').encode())
    out.write(str(val).encode() + b"\r\n")
out.write(("--%s\r\n" % boundary).encode())
out.write(b'Content-Disposition: form-data; name="file"; filename="correct_title.docx"\r\n')
out.write(b"Content-Type: application/octet-stream\r\n\r\n")
out.write(data + b"\r\n")
out.write(("--%s--\r\n" % boundary).encode())
body = out.getvalue()
req = urllib.request.Request(URL + "/api/check", data=body)
req.add_header("Content-Type", "multipart/form-data; boundary=" + boundary)
try:
    with urllib.request.urlopen(req, timeout=90) as resp:
        rj = json.loads(resp.read().decode("utf-8-sig"))
except urllib.error.HTTPError as e:
    rj = json.loads(e.read().decode("utf-8-sig"))
print("HTTP:", resp.status if 'resp' in dir() else 'err', "ok:", rj.get("ok"), "accepted:", rj.get("accepted"), "attempt:", rj.get("attempt"))
print("body keys:", list(rj.keys()))
for r in rj.get("checklist") or []:
    if r["id"] == "anonymization":
        print("ANON ROW:", json.dumps(r, ensure_ascii=False))
print("submissions dir:")
for f in sorted(os.listdir(os.path.join("data", "submissions"))):
    print("    ", f, os.path.getsize(os.path.join("data", "submissions", f)))
con = sqlite3.connect(os.path.join("data", "journal.sqlite"))
for r in con.execute("SELECT key, attempt, penalty, file_rel FROM submissions WHERE key LIKE ? ORDER BY attempt", ("%ри-200003",)).fetchall():
    print("DB row:", r)
con.close()