# -*- coding: utf-8 -*-
import sys
sys.path.insert(0, r"C:\Users\Александр Студент\OneDrive\Desktop\PROJECTYANDEXITOG")
from backend.norm import norm
got = norm("Иванов  Иван\tИванович")
exp = "иванов иван иванович"
with open(r"C:\Users\Александр Студент\OneDrive\Desktop\PROJECTYANDEXITOG\tools\norm_dbg.txt", "w", encoding="utf-8") as f:
    f.write("GOT: " + repr(got) + "\nEXP: " + repr(exp) + "\nEQ: " + str(got == exp))
    f.write("\nGOT-bytes: " + " ".join("%02x" % b for b in got.encode("utf-8")))