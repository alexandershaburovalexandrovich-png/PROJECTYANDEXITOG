# -*- coding: utf-8 -*-
import sys
sys.path.insert(0, r"C:\Users\Александр Шабуров\OneDrive\Desktop\PROJECTYANDEXITOG")
from backend.norm import norm
print("NORM:", repr(norm("Иванов  Иван\tИванович")))
from docx import Document
from docx.shared import Pt
from backend.checker import extract, run_checks

d = Document()
p = d.add_paragraph()
r = p.add_run("Кафедра интеллектуальных информационных систем УрФУ")
r.font.name = "Times New Roman"
r.font.size = Pt(14)
d.add_paragraph("ИнФО УрФУ")
d.add_paragraph("Екатеринбург 2026")
path = r"C:\Users\Александр Шабуров\OneDrive\Desktop\PROJECTYANDEXITOG\data\_dbg.docx"
d.save(path)
ex = extract(path, ".docx")
print("TEXT:", repr(ex["text"]))
print("FONTS:", ex.get("fonts"), "has_fonts:", ex.get("has_fonts"))
res = run_checks(ex, "иванов иван иванович")
print("CHECK:", [(c["id"], c["status"]) for c in res["checklist"]])
print("ACCEPTED:", res["accepted"])