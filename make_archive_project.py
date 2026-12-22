# -*- coding: utf-8 -*-
"""Архив всего проекта (кроме .git и транзиентных/заблокированных файлов) в zip рядом с папкой."""
import os, sys, time, zipfile

ROOT = os.getcwd()
OUT = os.path.join(os.path.dirname(ROOT), "PROJECTYANDEXITOG_архив_2026-12-20.zip")
IGNORE_DIRS = {".git", "__pycache__", ".pytest_cache", ".opencode"}
IGNORE_SUFFIX = ("journal.sqlite-wal", "journal.sqlite-shm")
SKIP_PATTERNS = ("data/_tmp_", "data/_75_replace_log.txt", "data/_probe_", "data/_dbg.docx",
                 "data/_blank.pdf", "data/_t.docx", "data/_anon.docx", "data/_tmp_anon_check.docx")

n, fail, size = 0, [], 0
t0 = time.time()
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    for dirpath, dirnames, filenames in os.walk(ROOT):
        dirnames[:] = [d for d in dirnames if d not in IGNORE_DIRS]
        for fn in filenames:
            if any(fn == s or fn.startswith(s.split("_", 1)[1] if False else s) for s in SKIP_PATTERNS):
                continue
            ap = os.path.join(dirpath, fn)
            rel = os.path.relpath(ap, ROOT)
            if ap == OUT or any(p in rel for p in ("__pycache__", ".pytest_cache")):
                continue
            name = "PROJECTYANDEXITOG/" + rel.replace("\\", "/")
            try:
                z.write(ap, name)
                n += 1
                size += os.path.getsize(ap)
            except Exception as e:
                fail.append((rel, str(e)[:60]))
print("архив:", OUT)
print("размер архива:", os.path.getsize(OUT), "байт")
print("файлов добавлено:", n, "| суммарно в архиве (несжато):", size, "байт | время:", round(time.time() - t0, 1), "с")
print("пропущено/ошибок:", len(fail))
for f in fail[:25]:
    print("   -", f[0], "|", f[1])
if not fail:
    print("все файлы проекта добавлены без ошибок")