# -*- coding: utf-8 -*-
import io, json, sys, urllib.request, urllib.error
sys.path.insert(0, r"C:\Users\Александр Студент\OneDrive\Desktop\PROJECTYANDEXITOG")
from docx import Document
from docx.shared import Pt

BASE = "http://127.0.0.1:8080"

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
            return r.status, r.read().decode("utf-8")[:400]
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode("utf-8")[:400]

ok_docx = build_docx([
    [("Министерство науки и высшего образования РФ", "Times New Roman", 14)],
    [("Уральский федеральный университет", "Times New Roman", 14)],
    [("ИнФО УрФУ", "Times New Roman", 14)],
    [("Кафедра интеллектуальных информационных систем УрФУ", "Times New Roman", 14)],
    [("Лабораторная работа №1", "Times New Roman", 14)],
    [("Выполнил: РИ-100001", "Times New Roman", 14)],
    [("Екатеринбург", "Times New Roman", 14), (" 2026", "Times New Roman", 14)],
])

fields = {"fio": "РИ-100001", "fio_short": "Иванов И.И.", "group": "ПИ-01"}
st, body = post(fields, ok_docx, "t.docx")
print("STATUS:", st)
print("BODY:", body)