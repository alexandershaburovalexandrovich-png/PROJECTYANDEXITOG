# -*- coding: utf-8 -*-
import io, json, os, sys, urllib.request, urllib.error
sys.path.insert(0, r"C:\Users\Александр Шабуров\OneDrive\Desktop\PROJECTYANDEXITOG")
from docx import Document
from docx.shared import Pt

BASE = "http://127.0.0.1:8080"
ROOT = r"C:\Users\Александр Шабуров\OneDrive\Desktop\PROJECTYANDEXITOG"

def build_docx(paras):
    d = Document()
    for p in paras:
        para = d.add_paragraph()
        for text, font, size in p:
            r = para.add_run(text)
            r.font.name = font
            r.font.size = Pt(size)
    b = io.BytesIO()
    d.save(b)
    b.seek(0)
    return b.read()

def post(fields, file_bytes, filename):
    boundary = "----WebKitFormBoundaryE2E"
    parts = []
    for k, v in fields.items():
        parts.append(f'--{boundary}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n{v}\r\n'.encode("utf-8"))
    parts.append(f'--{boundary}\r\nContent-Disposition: form-data; name="file"; filename="{filename}"\r\nContent-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document\r\n\r\n'.encode("utf-8"))
    parts.append(file_bytes)
    parts.append(f"\r\n--{boundary}--\r\n".encode("utf-8"))
    req = urllib.request.Request(BASE + "/api/check", data=b"".join(parts), method="POST",
                                 headers={"Content-Type": f"multipart/form-data; boundary={boundary}"})
    try:
        with urllib.request.urlopen(req) as r:
            return r.status, json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        return e.code, json.loads(e.read().decode("utf-8"))

ok = build_docx([
    [("Министерство науки и высшего образования РФ", "Times New Roman", 14)],
    [("Уральский федеральный университет", "Times New Roman", 14)],
    [("ИнФО УрФУ", "Times New Roman", 14)],
    [("Кафедра интеллектуальных информационных систем УрФУ", "Times New Roman", 14)],
    [("Лабораторная работа №1", "Times New Roman", 14)],
    [("Выполнил: Иванов Иван Иванович", "Times New Roman", 14)],
    [("Екатеринбург", "Times New Roman", 14), (" 2026", "Times New Roman", 14)],
])
st, j = post({"fio": "Иванов Иван Иванович", "group": "ПИ-01"}, ok, "t.docx")
print("ACCEPT:", st, j.get("accepted"), j.get("key_display"), "penalty", j.get("penalty"))
sub_dir = os.path.join(ROOT, "data", "submissions")
print("submissions dir exists:", os.path.exists(sub_dir))
if os.path.exists(sub_dir):
    for f in os.listdir(sub_dir):
        p = os.path.join(sub_dir, f)
        print("  entry:", f, "size:", os.path.getsize(p), "isdir:", os.path.isdir(p))
import openpyxl
wb = openpyxl.load_workbook(os.path.join(ROOT, "data", "groups.xlsx"), read_only=True, data_only=True)
ws = wb["ПИ-01"]
print("ПИ-01 rows:", [[ws.cell(row=r, column=c).value for c in (1, 2, 3)] for r in range(1, 5)])
wb.close()