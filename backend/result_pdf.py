# -*- coding: utf-8 -*-
"""PDF с результатами проверки лабораторной работы студента.

Имя файла: РезультатыПроверкиЛабораторнойРаботыСтудента№<зачётка>.pdf
Таблица: № | Критерий оценивания | Статус | Баллы (макс). Дополнительно — блок
«Блиц-вопросы» (ответ/верно/дельта), штраф за попытки и итог с оценкой.
Шрифт — Times New Roman из системных шрифтов Windows (кириллица)."""
import os
import datetime

from fpdf import FPDF

from . import standards

_FONT_DIR = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
_REGULAR = os.path.join(_FONT_DIR, "times.ttf")
_BOLD = os.path.join(_FONT_DIR, "timesbd.ttf")


def _font_path(bold=False):
    p = _BOLD if bold else _REGULAR
    return p if os.path.exists(p) else None


def _ensure_font(pdf, bold=False):
    p = _font_path(bold)
    if p:
        try:
            pdf.add_font("TR", "B" if bold else "", p, uni=True)
            return True
        except Exception:
            return False
    return False


def _grade_from(max_total, earned):
    """Оценка по пятибалльной шкале из «Критериев оценивания» (процент от максимума)."""
    if max_total <= 0:
        return "не зачтено"
    pct = earned / max_total * 100
    if pct >= 90:
        return "отлично"
    if pct >= 75:
        return "хорошо"
    if pct >= 60:
        return "удовлетворительно"
    return "не зачтено"


def build_result_pdf(ident, group, data, out_dir=None):
    """Собирает PDF и возвращает путь к сохранённому файлу."""
    ident = (ident or "").strip()
    fname = standards.RESULT_PDF_PREFIX + ident + ".pdf"
    out_dir = out_dir or standards.RESULT_PDF_DIR
    os.makedirs(out_dir, exist_ok=True)
    out_path = os.path.join(out_dir, fname)

    pdf = FPDF(format="A4", unit="mm")
    if not _ensure_font(pdf, False):
        pdf.set_font("Times", "", 13)
    else:
        pdf.set_font("TR", "", 13)
    pdf.set_auto_page_break(True, margin=15)
    pdf.add_page()

    title = "Результаты проверки лабораторной работы студента №" + ident
    pdf.multi_cell(0, 7, title, align="C")
    pdf.set_font_size(11)
    pdf.cell(0, 6, "Группа: " + (group or "—") + "  |  Дата формирования: " + datetime.datetime.now().strftime("%d.%m.%Y %H:%M"), ln=True, align="C")
    pdf.ln(3)

    head = ["№", "Критерий оценивания", "Статус", "Баллы (макс)"]
    rows = data.get("criteria") or []
    col_w = [10, 120, 32, 28]
    pdf.set_font_size(11)
    pdf.set_fill_color(220, 226, 236)
    for i, h in enumerate(head):
        pdf.cell(col_w[i], 7, h, border=1, fill=True, align="C")
    pdf.ln()
    for r in rows:
        status = r.get("status", "")
        earned = r.get("earned", 0)
        m = r.get("max", 0)
        vals = [str(r.get("n", "")), (r.get("label") or "")[:96], status, str(earned) + " (" + str(m) + ")"]
        for i, v in enumerate(vals):
            pdf.cell(col_w[i], 6.5, v, border=1, align="C" if i in (0, 2, 3) else "L")
        pdf.ln()

    pdf.ln(2)
    pdf.cell(0, 7, "Блиц-вопросы (ответы студента, +2 балла за верный ответ, максимум 10):", ln=True)
    qrows = data.get("questions") or []
    if qrows:
        qhead = ["№", "Вопрос (кратко)", "Ответ", "Верно", "Дельта"]
        qw = [10, 70, 60, 18, 18]
        for i, h in enumerate(qhead):
            pdf.cell(qw[i], 7, h, border=1, fill=True, align="C")
        pdf.ln()
        for q in qrows:
            delta = q.get("delta", 0)
            delta_s = ("+" + str(delta)) if isinstance(delta, int) and delta >= 0 else str(delta)
            vals = [str(q.get("n", "")), (q.get("question") or "")[:44], (q.get("answer") or "")[:30],
                    "да" if q.get("correct") is True else ("нет" if q.get("correct") is False else "—"),
                    delta_s]
            for i, v in enumerate(vals):
                pdf.cell(qw[i], 6, v, border=1, align="C" if i in (0, 3, 4) else "L")
            pdf.ln()
    else:
        pdf.cell(0, 6, "Ответов на блиц-вопросы не зафиксировано: 0 (10).", ln=True)

    pdf.ln(2)

    def kv(label, value):
        pdf.cell(95, 6.5, label, border=1)
        pdf.cell(0, 6.5, str(value), border=1, ln=True)

    kv("Вопросы: набрано (максимум)", str(data.get("question_earned", 0)) + " (" + str(data.get("question_max", 10)) + ")")
    kv("Штраф за попытки (последняя сдача)", "-" + str(data.get("penalty", 0)) + " (макс 10)")
    total = data.get("total_earned", 0)
    mtotal = data.get("max_total", standards.RESULT_MAX_TOTAL)
    final = data.get("final", 0)
    kv("Итого (критерии + вопросы − штраф)", str(total) + " (" + str(mtotal) + ")")
    kv("Итоговая сумма после штрафа", str(final))
    pdf.cell(0, 6.5, "Оценка по пятибалльной шкале: " + _grade_from(mtotal, final), ln=True)
    pdf.ln(2)
    pdf.set_font_size(10)
    pdf.multi_cell(0, 5, ("Примечание: автоматически проверяются титульный лист и ответы на блиц-вопросы. "
                          "Остальные критерии из «Критериев оценивания» (работоспособность кода — 25, "
                          "оформление и грамотность — 15, вычисления по методам — 40, сводная таблица — 10) "
                          "выставляет преподаватель по отчёту. Итог по пятибалльной шкале — процент от максимума "
                          "автоматической части (90–100 отлично, 75–89 хорошо, 60–74 удовлетворительно, менее 60 — не зачтено)."))

    pdf.output(out_path)
    return out_path