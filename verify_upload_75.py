# -*- coding: utf-8 -*-
import io, os, json, uuid, urllib.request, urllib.error, zipfile, glob, sys
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
URL = "http://127.0.0.1:8080"
p = os.path.join(os.getcwd(), "Тест_75процентов.docx")
print("файл на диске:", os.path.getsize(p), flush=True)
boundary = "----Tb" + uuid.uuid4().hex
out = io.BytesIO()
fields = {"fio": "РИ-300001", "fio_short": "Сидорова А.С.", "group": "ПИ-03", "password": "D6quPbrJ"}
for n, v in fields.items():
    out.write(("--%s\r\n" % boundary).encode())
    out.write(('Content-Disposition: form-data; name="' + n + '"\r\n\r\n').encode())
    out.write(str(v).encode() + b"\r\n")
out.write(("--%s\r\n" % boundary).encode())
fname_bytes = "Тест_75процентов.docx".encode("utf-8")
out.write(b'Content-Disposition: form-data; name="file"; filename="')
out.write(fname_bytes)
out.write(b'"\r\n')
out.write(b"Content-Type: application/octet-stream\r\n\r\n")
out.write(open(p, "rb").read())
out.write(b"\r\n")
out.write(("--%s--\r\n" % boundary).encode())
req = urllib.request.Request(URL + "/api/check", data=out.getvalue())
req.add_header("Content-Type", "multipart/form-data; boundary=" + boundary)
try:
    with urllib.request.urlopen(req, timeout=90) as r:
        code = r.status
        b = json.loads(r.read().decode("utf-8-sig"))
except urllib.error.HTTPError as e:
    code = e.code
    b = json.loads(e.read().decode("utf-8-sig"))
print("POST /api/check http", code, "accepted", b.get("accepted"), flush=True)
print("checklist:", [(r["id"], r["status"]) for r in (b.get("checklist") or [])], flush=True)
fs = glob.glob(os.path.join("data", "submissions", "*ри-300001*.docx"))
print("saved copies:", [os.path.basename(f) for f in fs], flush=True)
if fs:
    with zipfile.ZipFile(max(fs)) as z:
        xml = z.read("word/document.xml").decode("utf-8", "replace")
    print("РИ-300001/Сидорова в копии:", "РИ-300001" in xml, "Сидорова" in xml, flush=True)
try:
    r = json.loads(urllib.request.urlopen(URL + "/api/result?fio=%D0%A0%D0%98-300001&group=%D0%9F%D0%98-03&password=D6quPbrJ").read().decode("utf-8-sig"))
    crit = r.get("criteria") or []
    print("criteria:", [(c["id"], c["status"], c.get("earned"), c.get("max")) for c in crit], "| total", r.get("total_earned"), "/80 final", r.get("final"), flush=True)
except Exception as e:
    print("result err:", e, flush=True)