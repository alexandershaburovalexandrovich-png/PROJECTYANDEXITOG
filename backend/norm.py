# -*- coding: utf-8 -*-
"""Нормализация строк: общий для текста титульника, имён листов и ФИО."""
import re
import unicodedata

_MULTISPACE = re.compile(r"\s+")


def norm(s: str) -> str:
    if not isinstance(s, str):
        return ""
    s = unicodedata.normalize("NFKC", s)
    s = s.replace("\u00a0", " ").replace("\u2011", "-").replace("\u2013", "-").replace("\u2014", "-")
    s = _MULTISPACE.sub(" ", s)
    s = s.casefold()
    s = s.replace("ё", "е")
    return s.strip()


def norm_ws(s: str) -> str:
    """Как norm(), но без casefold — для отладки/превью."""
    if not isinstance(s, str):
        return ""
    s = unicodedata.normalize("NFKC", s).replace("\u00a0", " ")
    return _MULTISPACE.sub(" ", s).strip()


def year_candidates(text: str):
    """4-значные годы-кандидаты (20xx), порядок появления."""
    return re.findall(r"20\d{2}", text)