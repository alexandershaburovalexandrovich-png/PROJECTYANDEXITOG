# -*- coding: utf-8 -*-
import io, os, sys, zipfile
import openpyxl

import pytest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

from backend import standards
from backend.groups import GroupDir
from backend.checker import extract, run_checks
from backend.anonymizer import anonymize
from backend.norm import norm
from backend.store import Store


def _make_groups_xlsx(path, sheets):
    from openpyxl import Workbook
    wb = Workbook()
    for i, (name, rows) in enumerate(sheets.items()):
        ws = wb.active if i == 0 else wb.create_sheet(name)
        ws.title = name
        ws.cell(row=1, column=1, value="Номер зачетки")
        ws.cell(row=1, column=2, value="ФамилияИО")
        ws.cell(row=1, column=3, value="Дата сдачи")
        ws.cell(row=1, column=4, value="Статус")
        for n, v in enumerate(rows, start=2):
            ws.cell(row=n, column=1, value=v)
    wb.save(path)
    return path


@pytest.fixture(scope="session")
def groups_file(tmp_path_factory):
    p = tmp_path_factory.mktemp("data") / "groups_test.xlsx"
    _make_groups_xlsx(str(p), {"ПИ-01": ["РИ-100001", "РИ-100002", "РИ-100003"],
                               "ПИ-02": ["РИ-200001", "РИ-200002"]})
    return str(p)


@pytest.fixture()
def store(tmp_path):
    return Store(db_path=str(tmp_path / "journal.sqlite"), submissions_dir=str(tmp_path / "submissions"))


class TestNorm:
    def test_fio(self):
        assert norm("Иванов  Иван\tИванович") == "иванов иван иванович"
        assert norm("Ёлкин Артём") == "елкин артем"


class TestGroups:
    def test_found_with_hint(self, groups_file):
        g = GroupDir(groups_file)
        st, sheet, num = g.find("РИ-100002", "ПИ-01")
        assert st == "found" and sheet == "ПИ-01" and num == 2

    def test_found_without_hint_unique(self, groups_file):
        g = GroupDir(groups_file)
        st, sheet, num = g.find("РИ-200001", "")
        assert st == "found" and sheet == "ПИ-02" and num == 1

    def test_not_found(self, groups_file):
        g = GroupDir(groups_file)
        st, sheet, num = g.find("РИ-999999", "")
        assert st == "not_found"

    def test_seed_created_if_missing(self, tmp_path):
        p = str(tmp_path / "missing" / "g.xlsx")
        g = GroupDir(p)
        assert os.path.exists(p), "seed не создал файл"
        g.insert_or_update("РИ-100003", "Иванов И.И.", "ПИ-01", "12.12.2026", "сдал")
        st, sheet, num = g.find("РИ-100003", "ПИ-01")
        assert st == "found" and sheet == "ПИ-01" and num == 1

    def test_b_column_sorts_register(self, tmp_path):
        from openpyxl import Workbook
        p = str(tmp_path / "reg.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "ПИ-01"
        for c, h in enumerate(["Номер зачетки", "ФамилияИО", "Дата сдачи", "Статус"], start=1):
            ws.cell(row=1, column=c, value=h)
        wb.save(p)
        g = GroupDir(p)
        g.insert_or_update("РИ-700007", "Сидоров С.С.", "ПИ-01", "12.12.2026", "сдал")
        g.insert_or_update("РИ-700001", "Андреев А.А.", "ПИ-01", "12.12.2026", "сдал")
        g.insert_or_update("РИ-700005", "Борисов Б.Б.", "ПИ-01", "12.12.2026", "сдал")
        wb2 = openpyxl.load_workbook(p, read_only=True, data_only=True)
        ws2 = wb2["ПИ-01"]
        b_vals = [ws2.cell(row=r, column=2).value for r in range(2, ws2.max_row + 1)]
        wb2.close()
        nb = [norm(str(v)) for v in b_vals]
        assert all(nb[i] <= nb[i + 1] for i in range(len(nb) - 1)), "B-сортировка нарушена: %s" % b_vals


class TestChecker:
    def _docx(self, text_runs):
        from docx import Document
        from docx.shared import Pt
        d = Document()
        for para in text_runs:
            p = d.add_paragraph()
            for text, fname, size in para:
                r = p.add_run(text)
                if fname:
                    r.font.name = fname
                if size:
                    r.font.size = Pt(size)
        p = os.path.join(ROOT, "data", "_t.docx")
        d.save(p)
        return p

    def test_all_ok(self):
        p = self._docx([
            [("Министерство науки и высшего образования РФ", "Times New Roman", 14)],
            [("Уральский федеральный университет", "Times New Roman", 14)],
            [("ИнФО УрФУ", "Times New Roman", 14)],
            [("Кафедра интеллектуальных информационных систем УрФУ", "Times New Roman", 14)],
            [("Лабораторная работа №1", "Times New Roman", 14)],
            [("Выполнил: Иванов Иван Иванович", "Times New Roman", 14)],
            [("Екатеринбург", "Times New Roman", 14), (" 2026", "Times New Roman", 14)],
        ])
        ex = extract(p, ".docx")
        res = run_checks(ex, "иванов иван иванович")
        ids = {r["id"]: r["status"] for r in res["checklist"]}
        assert res["accepted"] is True
        assert ids["department"] == "ok" and ids["institute"] == "ok" and ids["city"] == "ok" and ids["year"] == "ok"

    def test_wrong_year_blocking(self):
        p = self._docx([
            [("УрФУ", "Times New Roman", 14)],
            [("ИнФО УрФУ", "Times New Roman", 14)],
            [("Кафедра интеллектуальных информационных систем УрФУ", "Times New Roman", 14)],
            [("Екатеринбург", "Times New Roman", 14), (" 2027", "Times New Roman", 14)],
        ])
        ex = extract(p, ".docx")
        res = run_checks(ex, "")
        assert res["accepted"] is False
        assert "year" in res["blocking_failed"]

    def test_style_soft(self):
        p = self._docx([
            [("УрФУ", "Arial", 12)],
            [("ИнФО УрФУ", "Arial", 12)],
            [("Кафедра интеллектуальных информационных систем УрФУ", "Arial", 12)],
            [("Екатеринбург", "Arial", 12), (" 2026", "Arial", 12)],
        ])
        ex = extract(p, ".docx")
        res = run_checks(ex, "")
        st = next(r for r in res["checklist"] if r["id"] == "style")
        assert st["status"] == "error"
        assert res["accepted"] is True

    def test_pdf_no_text(self, tmp_path):
        import fitz
        p = str(tmp_path / "empty.pdf")
        doc = fitz.open()
        doc.new_page()
        doc.save(p)
        doc.close()
        ex = extract(p, ".pdf")
        assert not (ex["text"] or "").strip()


class TestAnonymizer:
    def _docx_bytes(self, paras):
        from docx import Document
        d = Document()
        for t in paras:
            d.add_paragraph(t)
        b = io.BytesIO()
        d.save(b)
        b.seek(0)
        return b.read()

    def test_fio_replaced_whole_docx(self, tmp_path):
        src = tmp_path / "_anon.docx"
        src.write_bytes(self._docx_bytes(["Кафедра интеллектуальных информационных систем УрФУ", "Выполнил: РИ-100007", "Екатеринбург 2026"]))
        dst = tmp_path / "_anon_out.docx"
        st = anonymize(str(src), str(dst), "РИ-100007", None, 7, ".docx")
        assert st["status"] in ("ok", "partial")
        with zipfile.ZipFile(str(dst)) as z:
            xml = z.read("word/document.xml").decode("utf-8")
        assert "РИ-100007" not in xml


class TestStoreAttempts:
    def test_three_attempts_penalized(self, store):
        k = "ИИС-301:12"
        s1 = store.attempt_state(k)
        assert s1["state"] == "ok" and s1["attempt"] == 1
        store.register_attempt(k)
        s2 = store.attempt_state(k)
        assert s2["state"] == "ok" and s2["attempt"] == 2
        from backend.app import penalty_of
        assert penalty_of(3) == 10 and penalty_of(2) == 5 and penalty_of(1) == 0

    def test_window_resets(self, tmp_path):
        t0 = [1000000000000]
        s = Store(db_path=str(tmp_path / "w.sqlite"), submissions_dir=str(tmp_path / "sub_w"), now_func=lambda: t0[0])
        k = "ИВТ-101:1"
        st = s.attempt_state(k)
        assert st["state"] == "ok"
        s.register_attempt(k)
        for _ in range(3):
            s.attempt_state(k)
            s.register_attempt(k)
        t0[0] += (standards.WINDOW_MINUTES * 60 * 1000) + 1
        st2 = s.attempt_state(k)
        assert st2["state"] == "ok" and st2["attempt"] == 1