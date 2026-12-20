# -*- coding: utf-8 -*-
"""Проверка титульного листа: извлечение текста стр.1 + 6 строк чек-листа.

Блокирующие: department, institute, city, year (см. standards.BLOCKING).
Мягкие: style (жёлтый флаг, не блокирует), anonymization (не блокирует).
"""
import os
import re

import docx as python_docx

from . import standards
from .norm import norm, year_candidates

_RE_DEPARTMENT = re.compile(r"кафедра\s+интеллектуальных\s+информационных\s+систем")


def _first_page_break_index(paragraphs) -> int:
    """Индекс абзаца, после которого начинается вторая страница (по явному разрыву)."""
    for i, p in enumerate(paragraphs):
        for r in p.runs:
            if r._element.findall(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}br"):
                for br in r._element.findall(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}br"):
                    if br.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}type") == "page":
                        return i
    return len(paragraphs)


def _docx_collect(doc):
    """Текст 'первой страницы' тела + колонтитулы первой секции + статистика шрифтов."""
    paras = doc.paragraphs
    stop = _first_page_break_index(paras)
    body_text = []
    font_chars = {"ok": 0, "total": 0}
    font_ok_name = standards.FONT_NAME.casefold()

    def run_stats(run):
        if run.text:
            name = (run.font.name or "").casefold()
            size = run.font.size.pt if run.font.size is not None else None
            good = "times" in name and size is not None and abs(size - standards.FONT_SIZE_PT) <= standards.FONT_TOLERANCE_PT
            if good:
                font_chars["ok"] += len(run.text)
            font_chars["total"] += len(run.text)

    for i, p in enumerate(paras):
        if i >= stop:
            break
        body_text.append(p.text)
        for r in p.runs:
            run_stats(r)

    # таблицы документа (титульник часто свёрстан таблицей)
    table_text = []
    for t in doc.tables:
        for row in t.rows:
            cells = [c.text for c in row.cells]
            table_text.append(" ".join(cells))
            for c in row.cells:
                for p in c.paragraphs:
                    for r in p.runs:
                        run_stats(r)

    # колонтитулы первой секции
    hf_text = []
    try:
        sec = doc.sections[0]
        for part in (sec.header, sec.footer):
            for p in part.paragraphs:
                hf_text.append(p.text)
                for r in p.runs:
                    run_stats(r)
            for t in part.tables:
                for row in t.rows:
                    for c in row.cells:
                        for p in c.paragraphs:
                            hf_text.append(p.text)
                            for r in p.runs:
                                run_stats(r)
    except Exception:
        hf_text = []

    text = norm("\n".join(body_text + table_text + hf_text))
    footer_text = norm("\n".join(hf_text))
    return text, footer_text, font_chars


def _pdf_collect(path):
    import fitz

    doc = fitz.open(path)
    try:
        if doc.page_count == 0:
            return "", "", {"ok": 0, "total": 0}, False
        page = doc[0]
        plain = page.get_text() or ""
        d = page.get_text("dict")
        ok_n = total = 0
        has_font_info = False
        for b in d.get("blocks", []):
            for l in b.get("lines", []):
                for s in l.get("spans", []):
                    name = (s.get("font", "") or "").casefold()
                    size = s.get("size")
                    if name:
                        has_font_info = True
                    total += len(s.get("text", ""))
                    if "times" in name and size is not None and abs(size - standards.FONT_SIZE_PT) <= standards.FONT_TOLERANCE_PT:
                        ok_n += len(s.get("text", ""))
        return plain, plain, {"ok": ok_n, "total": total}, has_font_info
    finally:
        doc.close()


def extract(path, ext):
    if ext == ".pdf":
        text, footer, fonts, has_fonts = _pdf_collect(path)
        source = "pdf"
    else:
        d = python_docx.Document(path)
        text, footer, fonts = _docx_collect(d)
        has_fonts = True
        source = "docx"
    return {"text": text, "footer": footer, "fonts": fonts, "has_fonts": has_fonts, "source": source}


def _lower_third(text: str) -> str:
    lines = [l for l in text.split("\n") if l.strip()]
    if not lines:
        return ""
    n = max(1, int(len(lines) * standards.STYLE_RATIO))  # нижние 20% — но минимум 1 строка; ниже используем 30%
    # фактически берём нижние 30%
    k = max(1, int(len(lines) * 0.3))
    return norm("\n".join(lines[-k:]))


def run_checks(ex, fio_norm: str, anonym_status: str = "not_applied"):
    text = ex["text"]
    footer = ex["footer"]
    c = []

    # 1. кафедра
    found = _RE_DEPARTMENT.search(text)
    c.append({"id": "department", "label": "Кафедра", "status": "ok" if found else "error",
              "expected": standards.DEPARTMENT, "found": _norm_found(text, "кафедра"),
              "hint": "Точное название: «Кафедра интеллектуальных информационных систем УрФУ»", "blocking": True})

    # 2. институт (любой из двух эталонов)
    hit = [et for et in standards.INSTITUTES if et in text]
    c.append({"id": "institute", "label": "Институт", "status": "ok" if hit else "error",
              "expected": " или ".join(standards.INSTITUTES), "found": hit[0] if hit else _short(text),
              "hint": "Допускается «ИнФО УрФУ» либо «Институт новых информационных технологий УрФУ»", "blocking": True})

    # 3. город — в нижней трети (или в колонтитуле)
    region = norm(_lower_third(text) + "\n" + footer)
    c.append({"id": "city", "label": "Город", "status": "ok" if standards.CITY in region else "error",
              "expected": standards.CITY, "found": _short(region),
              "hint": "«Екатеринбург» ищется внизу первой страницы (или в колонтитуле)", "blocking": True})

    # 4. год — в нижней трети (или в колонтитуле)
    years = [y for y in year_candidates(region)]
    if standards.YEAR in years:
        status_y, found_y = "ok", standards.YEAR
    elif years:
        status_y, found_y = "error", years[0]
    else:
        status_y, found_y = "error", "не найден"
    c.append({"id": "year", "label": "Год", "status": status_y,
              "expected": standards.YEAR, "found": found_y,
              "hint": "Год ищется внизу первой страницы (строка с городом). 2027/2025 — ошибка.", "blocking": True})

    # 5. оформление (мягкая)
    fnt = ex["fonts"]
    if fnt["total"] == 0 and not ex["has_fonts"]:
        style_status, style_found = "unknown", "нет данных о шрифте в pdf"
    else:
        ratio = (fnt["ok"] / fnt["total"]) if fnt["total"] else 0.0
        style_status = "ok" if ratio >= standards.STYLE_RATIO else "error"
        style_found = f"{ratio:.0%} символов {standards.FONT_NAME} {int(standards.FONT_SIZE_PT)}pt"
    c.append({"id": "style", "label": "Оформление (шрифт/кегль)", "status": style_status,
              "expected": f"{standards.FONT_NAME} {int(standards.FONT_SIZE_PT)}pt (≥{int(standards.STYLE_RATIO*100)}% символов)",
              "found": style_found, "hint": "Times New Roman, 14 кегль на титульном листе", "blocking": standards.PILLORY or ("style" in standards.BLOCKING)})

    # 6. анонимизация (не блокирует)
    c.append({"id": "anonymization", "label": "Анонимизация (ФИО → №)", "status": anonym_status,
              "expected": "ФИО заменено на «№ N» в сохранённой копии", "found": anonym_status,
              "hint": "Журнал обезличен всегда; вырез применяется при приёме. Не блокирует сдачу.", "blocking": False})

    blocking_failed = [r for r in c if r["blocking"] and r["status"] == "error"]
    accepted = not blocking_failed
    return {"checklist": c, "accepted": accepted, "blocking_failed": [r["id"] for r in blocking_failed]}


def _norm_found(text: str, prefix: str) -> str:
    m = re.search(prefix + r"\s+[^.]{0,60}", text)
    if m:
        return _short(m.group(0))
    return _short(text)


def _short(s: str, n: int = standards.FOUND_TRUNCATE) -> str:
    s = norm(s)
    return s[:n] + ("…" if len(s) > n else "")