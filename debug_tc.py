# -*- coding: utf-8 -*-
import io, os, json, traceback, docx
from docx.shared import Pt

ROOT = os.getcwd()
os.chdir(ROOT)
import backend.app as appmod  # noqa
from fastapi.testclient import TestClient

d = docx.Document()
for txt in ["Министерство науки и высшего образования РФ",
            "Кафедра интеллектуальных информационных систем УрФУ",
            "ИнФО УрФУ", "Лабораторная работа №1",
            "Выполнил: Никто Н.Н.", "Зачетка: РИ-999999", "Екатеринбург 2026"]:
    p = d.add_paragraph(txt)
    for r in p.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(14)
src = os.path.join(ROOT, "data", "_tmp_tc.docx")
d.save(src)
data = open(src, "rb").read()

client = TestClient(appmod.app)
import backend.anonymizer as an
orig = an.anonymize
def wrap(src, dst, ident, extra, number, ext):
    try:
        r = orig(src, dst, ident, extra, number, ext)
        print("ANON OK", r, "dst exists:", os.path.exists(dst), "dst:", dst)
        return r
    except Exception as e:
        print("ANON EXC:", repr(e))
        traceback.print_exc()
        raise
an.anonymize = wrap
appmod.anonymize = wrap
try:
    resp = client.post("/api/check", data={"fio": "РИ-200003", "fio_short": "Тестов3 Т.Т.", "group": "ПИ-02", "password": "Tp200003x"},
                       files={"file": ("correct_title.docx", io.BytesIO(data), "application/octet-stream")})
    print("HTTP", resp.status_code)
    rj = resp.json()
    print("ok:", rj.get("ok"), "accepted:", rj.get("accepted"))
    for r in rj.get("checklist") or []:
        if r["id"] == "anonymization":
            print("ANON ROW:", json.dumps(r, ensure_ascii=False))
except Exception as e:
    traceback.print_exc()
finally:
    an.anonymize = orig