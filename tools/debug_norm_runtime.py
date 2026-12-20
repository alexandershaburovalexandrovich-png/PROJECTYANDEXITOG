# -*- coding: utf-8 -*-
import sys, importlib
sys.path.insert(0, r"C:\Users\Александр Шабуров\OneDrive\Desktop\PROJECTYANDEXITOG")
import backend.norm as m
importlib.reload(m)
src = open(m.__file__, encoding="utf-8").read()
out = []
out.append("module file: " + m.__file__)
out.append("has casefold line: " + str("casefold" in src))
out.append("has replace ё: " + str("replace" in src and "ё" in src))
got = m.norm("Ёлкин Артём")
out.append("GOT repr: " + repr(got))
out.append("GOT hex: " + " ".join("%04x" % ord(c) for c in got))
exp = "елкин артём"
out.append("EQ: " + str(got == exp))
open(r"C:\Users\Александр Шабуров\OneDrive\Desktop\PROJECTYANDEXITOG\tools\norm_runtime.txt", "w", encoding="utf-8").write("\n".join(out))