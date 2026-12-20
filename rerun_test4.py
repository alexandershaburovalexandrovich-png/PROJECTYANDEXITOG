# -*- coding: utf-8 -*-
import io, os, json, uuid, urllib.request, urllib.error, urllib.parse

ROOT = os.getcwd()
DATA = os.path.join(ROOT, "data")
URL = "http://127.0.0.1:8080"
RESULT = json.load(open(os.path.join(ROOT, "site_test_results.json"), encoding="utf-8"))


def add_student(ident, fio_short, group, password):
    import openpyxl
    pp = os.path.join(DATA, "students_passwords.xlsx")
    wb = openpyxl.load_workbook(pp)
    ws = wb[group] if group in wb.sheetnames else wb.create_sheet(group)
    rows = []
    for row in ws.iter_rows(min_row=2, max_col=7, values_only=True):
        a = row[0]
        if a is None or not str(a).strip():
            break
        rows.append(list(row))
    rows.append([ident, fio_short, password, 0, "", "", ""])
    for i, r in enumerate(rows):
        rr = 2 + i
        for j in range(7):
            ws.cell(row=rr, column=j + 1, value=(r[j] if j < len(r) else None))
    last = 2 + len(rows)
    if ws.max_row > last:
        ws.delete_rows(last + 1, ws.max_row - last)
    wb.save(pp)
    wb.close()
    print("registry: added", ident)


add_student("РИ-200007", "Тестов7 Т.Т.", "ПИ-02", "Tp200007x")

STUDENT = ("РИ-200007", "ПИ-02", "Tp200007x", "Тестов7 Т.Т.")


def multipart(fields, files):
    boundary = "----Tb" + uuid.uuid4().hex
    out = io.BytesIO()
    for name, val in fields.items():
        out.write(("--%s\r\n" % boundary).encode())
        out.write(('Content-Disposition: form-data; name="' + name + '"\r\n\r\n').encode())
        out.write(str(val).encode() + b"\r\n")
    for name, (fname, data) in files.items():
        out.write(("--%s\r\n" % boundary).encode())
        out.write(('Content-Disposition: form-data; name="' + name + '"; filename="' + fname + '"\r\n').encode())
        out.write(b"Content-Type: application/octet-stream\r\n\r\n")
        out.write(data if isinstance(data, bytes) else data.read())
        out.write(b"\r\n")
    out.write(("--%s--\r\n" % boundary).encode())
    body = out.getvalue()
    req = urllib.request.Request(URL + "/api/check", data=body)
    req.add_header("Content-Type", "multipart/form-data; boundary=" + boundary)
    return req


def post_check(record_book, group, password, fio_short, filename, file_bytes=None):
    if file_bytes is None:
        with open(os.path.join(ROOT, filename), "rb") as f:
            file_bytes = f.read()
    fields = {"fio": record_book, "fio_short": fio_short, "group": group, "password": password}
    req = multipart(fields, {"file": (filename, file_bytes)})
    try:
        with urllib.request.urlopen(req, timeout=90) as resp:
            return resp.status, json.loads(resp.read().decode("utf-8-sig"))
    except urllib.error.HTTPError as e:
        return e.code, json.loads(e.read().decode("utf-8-sig"))


def get_json(path, query=None):
    url = URL + path + ("?" + urllib.parse.urlencode(query) if query else "")
    try:
        with urllib.request.urlopen(url, timeout=30) as resp:
            raw = resp.read().decode("utf-8-sig")
            try:
                return resp.status, json.loads(raw)
            except json.JSONDecodeError:
                return resp.status, {"_raw": raw[:300]}
    except urllib.error.HTTPError as e:
        try:
            return e.code, json.loads(e.read().decode("utf-8-sig"))
        except Exception:
            return e.code, {"_raw": e.read().decode("utf-8-sig")[:300]}


name, rb = "Test4.pdf", "РИ-200007"
group, password, short = STUDENT[1], STUDENT[2], STUDENT[3]
print("=== FILE:", name, "| student:", rb, group)
res = {"file": name, "record_book": rb, "group": group,
       "key": group.lower() + ":" + rb.lower(),
       "size": os.path.getsize(os.path.join(ROOT, name)),
       "upload": None, "content_check": None, "scoring": None, "verdict": []}
code, body = post_check(rb, group, password, short, name)
cl = body.get("checklist") or []
res["upload"] = {"http": code, "ok": body.get("ok"), "accepted": body.get("accepted"),
                 "attempt": body.get("attempt"), "attempts_left": body.get("attempts_left"),
                 "penalty": body.get("penalty"), "hint": (body.get("hint") or "")[:140],
                 "question_delta_total": body.get("question_delta_total"),
                 "question_delta_session": body.get("question_delta_session"),
                 "preview_len": len(body.get("preview") or "")}
res["content_check"] = [{"id": r["id"], "label": r["label"], "status": r["status"],
                         "blocking": r.get("blocking"), "expected": r.get("expected"),
                         "found": (r.get("found") or "")[:100]} for r in cl]
c2, res2 = get_json("/api/result", {"fio": rb, "group": group, "password": password})
final_math = None
if res2.get("ok"):
    final_math = res2.get("final") == max(0, min(100, (res2.get("total_earned") or 0) - (res2.get("penalty") or 0)))
res["scoring"] = {"http": c2, "ok": res2.get("ok"), "submission_found": res2.get("submission_found"),
                  "criteria": res2.get("criteria"),
                  "question_earned": res2.get("question_earned"), "question_max": res2.get("question_max"),
                  "correct_answers": res2.get("correct_answers"), "penalty": res2.get("penalty"),
                  "total_earned": res2.get("total_earned"), "max_total": res2.get("max_total"),
                  "final": res2.get("final"), "attempts_used": res2.get("attempts_used"),
                  "avg_score_ceil": res2.get("avg_score_ceil"), "final_math_ok": final_math}
res["verdict"] = ["upload_http_ok" if code == 200 else "upload_http_FAIL",
                  "accepted" if body.get("accepted") else "rejected_content_check",
                  "final_math_ok" if final_math is True else "final_math_NA"]
RESULT["files"][name] = res
with open(os.path.join(ROOT, "site_test_results.json"), "w", encoding="utf-8") as f:
    json.dump(RESULT, f, ensure_ascii=False, indent=2)
print("saved. Test4:", "http", code, "accepted", body.get("accepted"),
      "| checklist:", [(c["id"], c["status"]) for c in cl],
      "| result http", c2, "final", res2.get("final"), "attempts_used", res2.get("attempts_used"))