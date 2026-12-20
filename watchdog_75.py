# -*- coding: utf-8 -*-
"""Ожидание освобождения Тест_75процентов.docx (OneDrive/Word lock) и замена его новой версией."""
import os, time, shutil

ROOT = os.getcwd()
TGT = os.path.join(ROOT, "Тест_75процентов.docx")
SRC = os.path.join(ROOT, "data", "_tmp_75_build.docx")
LOG = os.path.join(ROOT, "data", "_75_replace_log.txt")

deadline = time.time() + 900
last = "start"
while time.time() < deadline:
    try:
        if os.path.exists(TGT):
            os.remove(TGT)
        shutil.move(SRC, TGT)
        with open(LOG, "w", encoding="utf-8") as f:
            f.write("REPLACED OK: " + TGT + " size=" + str(os.path.getsize(TGT)) + " at=" + time.ctime())
        print("OK: заменён", TGT, os.path.getsize(TGT))
        raise SystemExit(0)
    except PermissionError as e:
        last = str(e)
        time.sleep(5)
with open(LOG, "w", encoding="utf-8") as f:
    f.write("TIMEOUT after 15 min (file stayed locked): " + last + " at=" + time.ctime())
print("timeout: файл так и не отпустился; запасной:", os.path.join(ROOT, "Тест_75процентов_v2.docx"))