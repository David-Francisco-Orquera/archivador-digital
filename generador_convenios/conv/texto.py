"""Utilidades de texto: normalizar para comparar, tipo título para nombres de vías."""
from __future__ import annotations

import re
import unicodedata

ACENTOS = {"interseccion": "intersección", "rio": "río", "galapagos": "galápagos", "pilaton": "pilatón",
           "tulcan": "tulcán", "via": "vía", "pimán": "pimán"}
MINUSCULAS = {"de", "del", "la", "las", "los", "el", "y", "e", "a", "al", "en", "hasta", "desde", "entre", "con"}


def sin_tildes(texto: str) -> str:
    t = unicodedata.normalize("NFD", texto)
    return unicodedata.normalize("NFC", "".join(c for c in t if unicodedata.category(c) != "Mn" or c == "̃"))


def clave(texto: str) -> str:
    """Forma para comparar: mayúsculas, sin tildes (conserva Ñ), sin signos, espacios simples."""
    t = sin_tildes((texto or "").upper()).replace("Ñ", "N")
    t = re.sub(r"[^A-Z0-9 ]+", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def espacios(texto: str) -> str:
    return re.sub(r"[ \t ]+", " ", (texto or "").replace(" ", " ")).strip()


def tipo_titulo(texto: str) -> str:
    """'CALLE RÍO PLATA DESDE CALLE RÍO PILATÓN' -> 'Calle Río Plata desde Calle Río Pilatón'."""
    palabras = espacios(texto).split(" ")
    salida = []
    for i, p in enumerate(palabras):
        baja = p.lower()
        baja = ACENTOS.get(baja, baja)
        if i > 0 and baja in MINUSCULAS:
            salida.append(baja)
        elif re.fullmatch(r"[IVXL]+|S/N|[A-Z]?\d+[A-Z]?|AV\.?", p.upper()):
            salida.append(p.upper() if not p.upper().startswith("AV") else "Av.")
        else:
            salida.append(baja[:1].upper() + baja[1:])
    return " ".join(salida)


def parecido(a: str, b: str) -> float:
    """0..1, parecido de dos textos (por palabras y por letras)."""
    from difflib import SequenceMatcher
    ca, cb = clave(a), clave(b)
    if not ca or not cb:
        return 0.0
    pa, pb = set(ca.split()), set(cb.split())
    jacc = len(pa & pb) / len(pa | pb)
    return max(jacc, SequenceMatcher(None, ca, cb).ratio() * 0.95)
