# -*- coding: utf-8 -*-
import os, sys
sys.path.insert(0, r"C:\Users\Александр Студент\OneDrive\Desktop\PROJECTYANDEXITOG")
import pytest
from backend.norm import norm as norm_fn

def test_fio_script():
    got = norm_fn("Иванов  Иван\tИванович")
    exp = "иванов иван иванович"
    with open(r"C:\Users\Александр Студент\OneDrive\Desktop\PROJECTYANDEXITOG\tools\norm_dbg2.txt", "w", encoding="utf-8") as f:
        f.write("GOT:" + repr(got) + "\nEXP:" + repr(exp) + "\nEQ:" + str(got == exp))
    assert got == exp