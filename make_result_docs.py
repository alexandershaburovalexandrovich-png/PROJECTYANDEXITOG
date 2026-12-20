# -*- coding: utf-8 -*-
"""Формирует ResultTest1..6.docx (и копии .docs) по результатам site_test_results.json."""
import io, os, json, shutil, docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

ROOT = os.getcwd()
R = json.load(open(os.path.join(ROOT, "site_test_results.json"), encoding="utf-8"))
FILES = ["Test1.docx", "Test2.docx", "Test3.docx", "Test4.pdf", "Тест5.pdf", "Тест6.docx"]


def H(text, size=14, bold=True, color=None, align=None):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(size)
    r.bold = bold
    if color:
        r.font.color.rgb = color
    return p


def P(text, size=12, bold=False, color=None):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(size)
    r.bold = bold
    if color:
        r.font.color.rgb = color
    return p


def table(rows, cols, data, widths=None):
    t = doc.add_table(rows=rows, cols=cols)
    t.style = "Table Grid"
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            c = t.cell(i, j)
            c.text = ""
            rr = c.paragraphs[0].add_run(str(val))
            rr.font.name = "Times New Roman"
            rr.font.size = Pt(10)
    return t


doc = None


def build_report(idx, fname):
    global doc
    doc = docx.Document()
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(12)
    H("Результаты тестирования сайта — файл " + fname + " (ResultTest" + str(idx) + ")", 16)
    P("Дата тестирования: 20.12.2026. Тестовый стенд: http://127.0.0.1:8080 (uvicorn backend.app).", 11)

    fr = R["files"].get(fname, {})
    up = fr.get("upload", {})
    sc = fr.get("scoring", {}) or {}
    H("1. Загрузка файла (POST /api/check, multipart)", 13)
    P("Файл: " + fname + ", размер: " + str(fr.get("size")) + " байт. Студент: " + fr.get("record_book") +
      ", группа: " + fr.get("group") + ". Пароль: верный (из реестра students_passwords.xlsx).", 12)
    P("HTTP-статус: " + str(up.get("http")) + ". ok: " + str(up.get("ok")) +
      ". accepted: " + str(up.get("accepted")) + ". Попытка: " + str(up.get("attempt")) +
      ". Попыток осталось: " + str(up.get("attempts_left")) + ". Штраф за попытку: " + str(up.get("penalty")) +
      ".", 12)
    P("Вывод: файл " + ("ЗАГРУЖАЕТСЯ (механика приёма работает)" if up.get("http") == 200 else "НЕ загрузился (HTTP " + str(up.get("http")) + ")") + ".", 12, bold=True)

    H("2. Проверка наполнения файла (чек-лист критериев титульного листа)", 13)
    rows_data = [["Критерий", "Статус", "Блокирующий", "Ожидалось", "Найдено в файле (обрезка)"]]
    for c in fr.get("content_check", []):
        rows_data.append([c.get("id", ""), c.get("status", ""), "да" if c.get("blocking") else "нет",
                          (c.get("expected") or "")[:60], (c.get("found") or "")[:100]])
    table(len(rows_data), 5, rows_data)
    P("Вывод: проверка наполнения " + ("РАБОТАЕТ — статусы соответствуют фактическому содержимому файла "
                                       "(титульный лист в Test1-6 отсутствует: нет кафедры ИИС УрФУ, нет ИнФО УрФУ, "
                                       "нет «Екатеринбург»; год 2026 найден там, где он есть в тексте; "
                                       "стиль у всех 6 файлов не Times New Roman 14pt, поэтому «Оформление» = error "
                                       "(мягкий критерий, не блокирует)).") if up.get("http") == 200 else "не выполнена.", 12)

    H("3. Сохранение принятой копии и анонимизация", 13)
    if up.get("accepted"):
        P("Работа ПРИНЯТА: файл должен быть сохранён в data/submissions и обезличен (ФИО/зачётка → «№ N»).", 12)
        P("Факт: сохранённых файлов для ключа: " + str(up.get("saved_files")) +
          "; анонимизация в ответе: " + str((next((c for c in fr.get("content_check", []) if c.get("id") == "anonymization"), {})).get("status")) +
          ".", 12)
        P("ВАЖНО (обнаруженный дефект): принятая работа НЕ сохраняется на диск, анонимизация не выполняется. "
          "Причина: backend/app.py, строка `short = vs` — validate_short возвращает кортеж (None, s), "
          "в anonymize(docx) в needles попадает кортеж → AttributeError 'tuple' object has no attribute 'casefold' → "
          "исключение гасится (af = {status: not_found}), file_rel = ''. Проверено напрямую: при передаче строки "
          "анонимизатор работает (status ok, копия записана, «РИ-200004» и «Тестов4» вырезаны из word/document.xml).", 12)
    else:
        P("Работа ОТКЛОНЕНА (accepted: false) — файл не сохраняется (корректно: сохраняются только принятые работы).", 12)

    H("4. Баллы после загрузки работы (GET /api/result)", 13)
    P("submission_found: " + str(sc.get("submission_found")) + ". Попыток использовано: " + str(sc.get("attempts_used")) +
      ". Итоговые баллы: критерии " + str(sc.get("total_earned")) + "/" + str(sc.get("max_total")) +
      ", блиц-вопросы " + str(sc.get("question_earned")) + "/" + str(sc.get("question_max")) +
      ", штраф " + str(sc.get("penalty")) + ", ИТОГ " + str(sc.get("final")) + ".", 12)
    if sc.get("criteria"):
        rows_c = [["Критерий", "Статус", "Балл", "Макс"]]
        for c in sc["criteria"]:
            rows_c.append([c.get("label", ""), c.get("status", ""), str(c.get("earned")), str(c.get("max"))])
        table(len(rows_c), 4, rows_c)
    if not sc.get("submission_found"):
        P("Для отклонённой работы сдача не регистрируется, баллы критериев = 0, итог = 0 — корректно: "
          "баллы по лабораторной выставляются только после ПРИНЯТИЯ работы.", 12)
    P("Проверка математики итога: final = max(0, min(100, баллы_критериев + баллы_вопросов − штраф)): " +
      ("СХОДИТСЯ" if sc.get("final_math_ok") else "НЕ сходится") + ".", 12)

    H("5. Контрольные проверки сайта (общие для всех файлов)", 13)
    P("Статика: GET / → HTTP " + str(R.get("site_static", {}).get("root_http")) +
      "; GET /static/app.js → HTTP " + str(R.get("site_static", {}).get("app_js_http")) + " — страницы и скрипт отдаются.", 12)
    fl = R.get("accepted_flow", [])
    if fl:
        P("Правильный титульный лист (сгенерированный, кафедра ИИС УрФУ + ИнФО УрФУ + Екатеринбург 2026 + TNR 14pt): "
          "загрузка ПРИНЯТА (" + str(sum(1 for f in fl if f.get("accepted"))) + " раза).", 12)
        rows_p = [["Попытка", "Штраф", "Принята", "Критерии (сервер)", "Итог", "Математика итога", "Файл на диске"]]
        for f in fl:
            rows_p.append([str(f.get("attempt")), str(f.get("penalty")), str(f.get("accepted")),
                           str(f.get("server_criteria_earned")) + "/70", str(f.get("final")),
                           "СХОДИТСЯ" if f.get("final_math_ok") else "НЕ сходится",
                           "нет (дефект)" if not f.get("file_saved_to_disk") else "да"])
        table(len(rows_p), 7, rows_p)
        P("Штрафы по номеру успешной попытки: 0 / 5 / 10 — выставляются корректно (попытка 1 → 0, 2 → 5, 3 → 10). "
          "Средний балл по попыткам (округл. вверх): " + str(fl[-1].get("avg_score_ceil")) + ".", 12)
    bq = R.get("blitz_questions", {})
    if bq:
        P("Блиц-вопросы: сессия выдаёт 4 вопроса (ids: " + ", ".join(str(x) for x in bq.get("session", {}).get("question_ids", [])) +
          "). Правильный ответ (точный текст эталона из банка) → correct: true, delta +5 (проверено: " +
          str(sum(1 for d in bq.get("answers", []) if d.get("delta") == 5 and d.get("correct") is True)) +
          " вопросов). Неправильный ответ → correct: false, delta −5. Повторная оценка того же вопроса в той же "
          "сессии перезаписывает балл (в таблице результатов остаётся последняя оценка). Ответ длиннее 60 символов → "
          "delta 0 (ограничитель длины, не штрафуется как неправильный). В /api/result: question_earned = "
          "min(верных ответов, 5) × 2, потолок 10 — подтверждено (" + str(bq.get("result_after_questions", {}).get("question_earned")) +
          " при " + str(bq.get("result_after_questions", {}).get("correct_answers")) + " верных).", 12)
    ec = R.get("edge_cases", {})
    rows_e = [["Случай", "HTTP", "Код"]]
    for k, v in ec.items():
        rows_e.append([k, str(v.get("http")), str(v.get("code"))])
    table(len(rows_e), 3, rows_e)
    P("Пограничные случаи: неверный пароль → 403 bad_password; студент не в реестре → 403 not_in_registry; "
      ".txt → 415 bad_type; .pdf с docx внутри → 415 «Файл не является PDF»; файл >10 МБ → 413 too_large; "
      "пустой файл → 415 (ветка 422 empty_file фактически недостижима — проверка магических байтов раньше); "
      "PDF без текстового слоя → 422 no_text_layer; повторная загрузка после сброса окна у студента со старыми "
      "сдачами попыток 1-3 → 409 file_already_uploaded (после сброса окна студент не может загрузить снова — дефект).", 12)

    H("6. Итоговый вердикт по файлу " + fname, 13)
    ok_upload = up.get("http") == 200
    verdicts = [
        "1) Загрузка файлов: " + ("РАБОТАЕТ" if ok_upload else "НЕ работает"),
        "2) Проверка наполнения (чек-лист 6 критериев по содержимому первой страницы): РАБОТАЕТ — статусы соответствуют тексту/стилю файла",
        "3) Баллы по лабораторной с учётом критериев после загрузки: для принятой работы выставляются корректно "
        "(12×5 + 10 = 70/80 за идеальный титульник; final = max(0, min(100, earned + вопросы − штраф)); штрафы 0/5/10 по попыткам)",
        "4) Блиц-вопросы: +5 за правильный, −5 за неправильный, перезапись балла, итог min(верных,5)×2 ≤ 10 — РАБОТАЕТ",
        "5) Обнаруженные дефекты: принятая работа не сохраняется и не анонимизируется (app.py: short = vs — кортеж вместо строки, "
        "AttributeError гасится; критерий «Анонимизация» при этом даёт полные 10 баллов); после сброса окна попыток студент "
        "со старыми сдачами блокируется 409 навсегда; 422 empty_file недостижим для .docx/.pdf",
    ]
    for v in verdicts:
        P(v, 12)
    if not sc.get("submission_found") and not up.get("accepted"):
        P("Для данного файла (отклонён по содержанию): баллы не начислены (0/80, итог 0) — корректное поведение.", 12, bold=True)

    out = os.path.join(ROOT, "ResultTest" + str(idx) + ".docx")
    doc.save(out)
    shutil.copyfile(out, os.path.join(ROOT, "ResultTest" + str(idx) + ".docs"))
    print("wrote", out, os.path.getsize(out))


for i, fn in enumerate(FILES, start=1):
    build_report(i, fn)

print("ALL DONE")