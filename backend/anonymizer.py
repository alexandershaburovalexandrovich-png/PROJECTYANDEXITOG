# -*- coding: utf-8 -*-
"""Анонимизация принятой работы: идентификатор (номер зачётки РИ-ХХХХХХ в record_book-режиме,
ФИО — в fio_group-режиме) и, если передан, короткая запись «Фамилия И.О.» заменяются на «№ N»
(позиция в списке группы — сейчас номер строки листа; при ФИО-режиме это и есть «№ в списке»).

docx: замена во всех текстовых частях (word/document.xml, header*, footer*) на уровне w:t.
      Запасной вариант — первый токен идентификатора (фамилия/префикс РИ-) на первой странице
      (до первого разрыва страницы), если полное совпадение нигде не найдено.
pdf: redaction на стр.1 (титульник): закрашиваем и пишем номер поверх (поиск каждого needle).

Возвращает статус для строки чек-листа anonymization: 'ok' | 'partial' | 'not_found'.
"""
import os
import re
import zipfile

from . import standards
from .norm import norm

try:
    import fitz  # PyMuPDF
    _HAS_PDF = True
except Exception:
    _HAS_PDF = False

_WT_RE = re.compile(r"<w:t[^>]*>(.*?)</w:t>", re.DOTALL)
_XML_ESC = {"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;"}
_SPLIT_RE = re.compile(r"\s+")


def _xml_escape(s: str) -> str:
    return "".join(_XML_ESC.get(ch, ch) for ch in s)


def _norm_space(s: str) -> str:
    return _SPLIT_RE.sub(" ", s).strip()


def _label(number: int) -> str:
    return standards.ANONYM_LABEL.format(number=number)


def _replace_in_xml_text(xml: str, needles, repl: str):
    """Замена needles (casefold) внутри содержимого w:t, не трогая разметку."""
    count = 0
    cf = [n.casefold() for n in needles]

    def _m(m):
        nonlocal count
        text = _unescape(m.group(1))
        out = []
        rest = text
        while True:
            pos = -1
            which = None
            for n in cf:
                p = rest.casefold().find(n)
                if p >= 0 and (pos < 0 or p < pos):
                    pos, which = p, n
            if pos < 0:
                out.append(rest)
                break
            out.append(rest[:pos])
            out.append(repl)
            count += 1
            rest = rest[pos + len(which):]
        return "<w:t>" + _xml_escape("".join(out)) + "</w:t>"

    return _WT_RE.sub(_m, xml), count


def _unescape(s: str) -> str:
    return (s.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"'))


def _docx_parts(z):
    names = [n for n in z.namelist() if n.startswith("word/") and n.endswith(".xml")]
    out = []
    for n in names:
        b = os.path.basename(n)
        if b.startswith("header") or b.startswith("footer") or n == "word/document.xml":
            out.append(n)
    return out


def _surname_token(ident: str) -> str:
    t = ident.split()
    return t[0] if t else ""


def anonymize_docx(src_path, dst_path, ident, extra, number):
    needles = [n for n in (ident, extra) if n]
    ident_n = norm(ident)
    total = 0
    stats = {"full_replaced": 0, "surname_fallback": False, "scope": standards.ANONYM_SCOPE["docx"], "status": "not_found"}
    if not ident_n and not needles:
        return stats

    with zipfile.ZipFile(src_path) as zin:
        names = _docx_parts(zin)
        if not names and needles:
            return stats
        new_contents = {}
        for n in names:
            data = zin.read(n).decode("utf-8")
            new_xml, c = _replace_in_xml_text(data, needles, _label(number))
            new_contents[n] = new_xml
            total += c
        stats["full_replaced"] = total

        # общий текст документа (norm) — какие needles не нашлись целиком (короткое ФИО часто
        # разбито на runs → делаем запасной проход по первому токену на первой странице)
        doc_xml_all = zin.read("word/document.xml").decode("utf-8")
        texts_all = re.findall(r"<w:t[^>]*>(.*?)</w:t>", doc_xml_all)
        concat_norm = norm(" ".join(_unescape(t) for t in texts_all))
        if needles:
            doc_xml = new_contents.get("word/document.xml", "")
            body_idx = doc_xml.find("<w:body")
            if body_idx >= 0:
                body = doc_xml[body_idx:]
                pb = body.find('<w:br w:type="page"/>')
                region = body if pb < 0 else body[:pb]
                for needle in needles:
                    if needle and norm(needle) not in concat_norm:
                        tok = needle.split()[0]
                        if len(tok) >= 3:
                            new_region, c2 = _replace_in_xml_text(region, [tok], _label(number))
                            if c2:
                                stats["surname_fallback"] = True
                                total += c2
                                new_contents["word/document.xml"] = doc_xml.replace(region, new_region, 1)

        with zipfile.ZipFile(dst_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in new_contents:
                    zout.writestr(item, new_contents[item.filename].encode("utf-8"))
                else:
                    zout.writestr(item, zin.read(item.filename))

    stats["status"] = "ok" if stats["full_replaced"] else ("partial" if stats["surname_fallback"] else "not_found")
    return stats


def anonymize_pdf(src_path, dst_path, ident, extra, number):
    if not _HAS_PDF:
        return {"status": "not_found", "note": "PDF-анон недоступен: нет PyMuPDF (fitz)"}
    import fitz

    needles = [n for n in (ident, extra) if n]
    stats = {"full_replaced": 0, "surname_fallback": False, "scope": "page1"}
    if not needles:
        stats["status"] = "not_found"
        return stats

    doc = fitz.open(src_path)
    try:
        page = doc[0] if doc.page_count else None
        found = False
        if page is not None:
            for needle in needles:
                rects = page.search_for(needle) or []
                for r in rects:
                    page.add_redact_annot(r, text=_label(number), fontsize=11, align=fitz.TEXT_ALIGN_CENTER)
                if rects:
                    found = True
                    stats["full_replaced"] += len(rects)
            page.apply_redactions()
        if not found and page is not None:
            tok = _surname_token(ident) or _surname_token(extra or "")
            if tok and len(tok) >= 3:
                rects = page.search_for(tok) or []
                for r in rects:
                    page.add_redact_annot(r, text=_label(number), fontsize=11, align=fitz.TEXT_ALIGN_CENTER)
                if rects:
                    stats["surname_fallback"] = True
                    stats["full_replaced"] += len(rects)
                page.apply_redactions()
        doc.save(dst_path, deflate=True, garbage=4)
    finally:
        doc.close()

    stats["status"] = "ok" if (stats["full_replaced"] and not stats["surname_fallback"]) else ("partial" if stats["surname_fallback"] else "not_found")
    return stats


def anonymize(src_path, dst_path, ident, extra, number, ext):
    if ext == ".pdf":
        return anonymize_pdf(src_path, dst_path, ident, extra, number)
    return anonymize_docx(src_path, dst_path, ident, extra, number)