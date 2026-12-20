# -*- coding: utf-8 -*-
"""E2E (режим зачёток): поля fio=зачётка РИ-ХХХХХХ, fio_short=Фамилия И.О., group + файл.
Приём (penalty0/attempt1/чек-лист ok) → отказ по году (attempt2) → 4-я в окне 429 →
status не тратит попытку → неизвестный идент 422 → PDF без слоя 422 → обезличенная копия
(зачётка и short отсутствуют) → строка реестра (A номер, B short, C дата, D сдал) →
журнал без идентификатора → шапки 4 колонок."""
import io, json, os, sys, urllib.request, urllib.error, urllib.parse, glob, zipfile, sqlite3, pathlib
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from backend.norm import norm
from docx import Document
from docx.shared import Pt

BASE = "http://127.0.0.1:8080"
IDENT = "РИ-100001"
SHORT = "Иванов И.И."
GROUP = "ПИ-01"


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
        parts.append(f'--{boundary}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n{v}\r\n')
    parts.append(f'--{boundary}\r\nContent-Disposition: form-data; name="file"; filename="{filename}"\r\n'
                 'Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document\r\n\r\n')
    parts.append(file_bytes)
    parts.append(f"\r\n--{boundary}--\r\n")
    body = "".join(p if isinstance(p, str) else "" for p in parts).encode("utf-8")
    # file_bytes already included as str above? rebuild properly:
    body = b"".join((p if isinstance(p, bytes) else p.encode("utf-8")) for p in parts)
    req = urllib.request.Request(BASE + "/api/check", data=body, method="POST",
                                 headers={"Content-Type": f"multipart/form-data; boundary={boundary}"})
    try:
        with urllib.request.urlopen(req) as r:
            return r.status, json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        return e.code, json.loads(e.read().decode("utf-8"))


ok_docx = build_docx([
    [("Министерство науки и высшего образования РФ", "Times New Roman", 14)],
    [("Уральский федеральный университет", "Times New Roman", 14)],
    [("ИнФО УрФУ", "Times New Roman", 14)],
    [("Кафедра интеллектуальных информационных систем УрФУ", "Times New Roman", 14)],
    [("Лабораторная работа №1", "Times New Roman", 14)],
    [("Выполнил: Иванов И.И. РИ-100001", "Times New Roman", 14)],
    [("Екатеринбург", "Times New Roman", 14), (" 2026", "Times New Roman", 14)],
])
bad_docx = build_docx([
    [("УрФУ", "Times New Roman", 14)],
    [("ИнФО УрФУ", "Times New Roman", 14)],
    [("Кафедра интеллектуальных информационных систем УрФУ", "Times New Roman", 14)],
    [("Екатеринбург", "Times New Roman", 14), (" 2027", "Times New Roman", 14)],
])

fld = {"fio": IDENT, "fio_short": SHORT, "group": GROUP}

st, j = post(dict(fld), ok_docx, "t.docx")
print("1 accept:", st, j.get("accepted"), j.get("key_display"), "penalty", j.get("penalty"), "attempt", j.get("attempt"))
ids = {r["id"]: r["status"] for r in j.get("checklist", [])}
print("   checklist:", ids)
assert st == 200 and j.get("accepted") is True and j.get("penalty") == 0, f"accept failed: {j}"

st, j = post(dict(fld), bad_docx, "t2.docx")
print("2 bad year:", st, "accepted", j.get("accepted"), "attempt", j.get("attempt"))
assert st == 200 and j.get("accepted") is False and j.get("attempt") == 2, "bad-year failed"

st, j = post(dict(fld), bad_docx, "t3.docx")
st, j = post(dict(fld), bad_docx, "t4.docx")
print("4 fourth:", st, "code", j.get("code"))
assert st == 429 and j.get("code") == "attempts_exhausted", "exhausted failed"

q = urllib.parse.urlencode({"fio": "РИ-200001", "group": "ПИ-02"})
with urllib.request.urlopen(BASE + "/api/status?" + q) as r:
    stt = json.loads(r.read().decode("utf-8"))
print("5 status:", stt.get("ok"), stt.get("key_display"), "attempt", stt.get("attempt"))
assert stt.get("attempt") == 1, "status spent attempt"

ok_docx_u = build_docx([
    [("Министерство науки и высшего образования РФ", "Times New Roman", 14)],
    [("Уральский федеральный университет", "Times New Roman", 14)],
    [("ИнФО УрФУ", "Times New Roman", 14)],
    [("Кафедра интеллектуальных информационных систем УрФУ", "Times New Roman", 14)],
    [("Лабораторная работа №1", "Times New Roman", 14)],
    [("Выполнил: Никто Н.Н. РИ-999999", "Times New Roman", 14)],
    [("Екатеринбург", "Times New Roman", 14), (" 2026", "Times New Roman", 14)],
])

st, j = post({"fio": "РИ-999999", "fio_short": "Никто Н.Н.", "group": "ПИ-01"}, ok_docx_u, "t5.docx")
print("6 unknown ident (auto-register on accept):", st, "accepted", j.get("accepted"), "attempt", j.get("attempt"))
assert st == 200 and j.get("accepted") is True, "unknown ident auto-accept failed"
wb6 = openpyxl.load_workbook(os.path.join(ROOT, "data", "groups.xlsx"), read_only=True, data_only=True)
ws6 = wb6["ПИ-01"]
rows6 = [[ws6.cell(row=r, column=c).value for c in (1, 2, 3, 4)] for r in range(2, ws6.max_row + 1)]
wb6.close()
print("   ПИ-01 rows after auto-register:", rows6)
assert any(r[0] == "РИ-999999" and r[1] == "Никто Н.Н." and r[3] == "сдал" for r in rows6), "auto-register row missing"
nb6 = [norm(str(r[1] or "")) for r in rows6]
assert all(nb6[i] <= nb6[i + 1] for i in range(len(nb6) - 1)), "ПИ-01 B-sort broken: %s" % rows6

import fitz
pdf_file = os.path.join(ROOT, "data", "_blank.pdf")
doc = fitz.open(); doc.new_page(); doc.save(pdf_file); doc.close()
with open(pdf_file, "rb") as f:
    pdf_bytes = f.read()
st, j = post({"fio": "РИ-200001", "fio_short": "Петров П.П.", "group": "ПИ-02"}, pdf_bytes, "blank.pdf")
print("7 pdf no text:", st, "code", j.get("code"))
assert st == 422 and j.get("code") == "no_text_layer", "pdf failed"

subs = glob.glob(os.path.join(ROOT, "data", "submissions", "*.docx"))
print("8 submissions:", len(subs), "valid zip:", [zipfile.is_zipfile(f) for f in subs])
assert subs and zipfile.is_zipfile(subs[-1]), "anonymized copy missing"
with zipfile.ZipFile(subs[-1]) as z:
    xml = z.read("word/document.xml").decode("utf-8")
print("   ident in copy absent:", "РИ-100001" not in xml, "| short in copy absent:", "Иванов И.И." not in xml)
assert "РИ-100001" not in xml and "Иванов И.И." not in xml, "ident/short not removed"

wb = openpyxl.load_workbook(os.path.join(ROOT, "data", "groups.xlsx"), read_only=True, data_only=True)
ws = wb["ПИ-01"]
rows = [[ws.cell(row=r, column=c).value for c in (1, 2, 3, 4)] for r in range(2, ws.max_row + 1)]
wb.close()
print("9 ПИ-01 rows:", rows)
assert any(r[0] == "РИ-100001" and r[1] == "Иванов И.И." and r[3] == "сдал" for r in rows), "register A+short+status missing"
b_norms = [norm(str(r[1] or "")) for r in rows]
assert all(b_norms[i] <= b_norms[i + 1] for i in range(len(b_norms) - 1)), "B-sort broken: %s" % rows

wb2 = openpyxl.load_workbook(os.path.join(ROOT, "data", "groups.xlsx"), read_only=True, data_only=True)
ws_h = wb2["ПИ-01"]
heads = [ws_h.cell(row=1, column=c).value for c in (1, 2, 3, 4)]
wb2.close()
print("11 headers:", heads)
assert heads == ["Номер зачетки", "ФамилияИО", "Дата сдачи", "Статус"], f"headers wrong: {heads}"

jm = pathlib.Path(ROOT, "data", "journal.sqlite")
fio_in_journal = False
if jm.exists():
    con = sqlite3.connect(str(jm))
    for t in ("attempts", "submissions"):
        for row in con.execute(f"SELECT * FROM {t}"):
            blob = " ".join(str(c) for c in row)
            if "Иванов" in blob or "РИ-100001" in blob:
                fio_in_journal = True
    con.close()
print("10 journal has ident:", fio_in_journal)
assert not fio_in_journal, "journal must not store ident/short"

ok_docx2 = build_docx([
    [("Министерство науки и высшего образования РФ", "Times New Roman", 14)],
    [("Уральский федеральный университет", "Times New Roman", 14)],
    [("ИнФО УрФУ", "Times New Roman", 14)],
    [("Кафедра интеллектуальных информационных систем УрФУ", "Times New Roman", 14)],
    [("Лабораторная работа №1", "Times New Roman", 14)],
    [("Выполнил: Тестов Т.Т. РИ-900123", "Times New Roman", 14)],
    [("Екатеринбург", "Times New Roman", 14), (" 2026", "Times New Roman", 14)],
])

fld2 = {"fio": "РИ-900123", "fio_short": "Тестов Т.Т.", "group": "ПИ-03"}
st, j = post(dict(fld2), ok_docx2, "t2b.docx")
print("12 new-student accept:", st, j.get("accepted"), j.get("key_display"), "penalty", j.get("penalty"), "attempt", j.get("attempt"))
assert st == 200 and j.get("accepted") is True, "new-student accept failed"

wb3 = openpyxl.load_workbook(os.path.join(ROOT, "data", "groups.xlsx"), read_only=True, data_only=True)
ws3 = wb3["ПИ-03"]
rows3 = [[ws3.cell(row=r, column=c).value for c in (1, 2, 3, 4)] for r in range(2, ws3.max_row + 1)]
wb3.close()
print("13 ПИ-03 rows after new student:", rows3)
assert any(r[0] == "РИ-900123" and r[1] == "Тестов Т.Т." and r[3] == "сдал" for r in rows3), "new student not auto-registered in ПИ-03"
nb3 = [norm(str(r[1] or "")) for r in rows3]
assert all(nb3[i] <= nb3[i + 1] for i in range(len(nb3) - 1)), "ПИ-03 B-sort broken: %s" % rows3print("E2E ALL PASSED")
