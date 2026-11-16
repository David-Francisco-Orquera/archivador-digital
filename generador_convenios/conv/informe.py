"""Informe Técnico de Viabilidad (.docx): se toma el objetivo general, que va citado en el convenio."""
from __future__ import annotations

import re
from pathlib import Path

import docx

from .texto import clave, espacios


def leer_informe(ruta: str | Path) -> dict:
    d = docx.Document(str(ruta))
    textos = [espacios(p.text) for p in d.paragraphs if p.text.strip()]
    r = {"archivo": Path(ruta).name, "objeto": "", "objetivo_general": ""}
    for i, t in enumerate(textos):
        if t.upper().startswith("OBJETO:"):
            r["objeto"] = espacios(t.split(":", 1)[1])
        if clave(t) == "OBJETIVO GENERAL" and i + 1 < len(textos):
            r["objetivo_general"] = re.sub(r"^[-•]\s*", "", textos[i + 1])
    return r
