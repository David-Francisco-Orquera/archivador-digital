"""Cómo se une un pago de SmartGob con una obra de su matriz, y qué tan segura es esa unión (David 22/12).

- «codigo»: el contrato, convenio o proceso escrito en su matriz es EXACTAMENTE el de SmartGob, y en la misma
  parroquia. Es la única unión que puede quitar una obra del Excel 3.
- «confirmada»: se unió solo por el nombre (o por un código parecido) y usted dijo una vez que sí es esa obra.
- «por_confirmar»: se unió solo por el nombre del barrio y de la obra, o por un código casi igual (por ejemplo
  DA-UEC-226-125 en SmartGob y DA-UEC-2026-125 en su matriz). Se muestra, pero nunca quita una obra.
- Si usted dijo que NO es esa obra, la unión no se vuelve a proponer.

Lo que usted responde se guarda en Documentos\\Matriz PP\\datos\\uniones_confirmadas.json (en su PC).
"""
from __future__ import annotations

import datetime as dt
import json
import re
from difflib import SequenceMatcher
from functools import lru_cache
from pathlib import Path

from . import lectura as L

CODIGO, CONFIRMADA, POR_CONFIRMAR = "codigo", "confirmada", "por_confirmar"
TEXTO = {CODIGO: "Segura: mismo contrato o convenio",
         CONFIRMADA: "Confirmada por usted",
         POR_CONFIRMAR: "Dudosa: solo por nombre (confírmela)"}
_RX_CODIGO_SUELTO = re.compile(r"\b([A-Z]{2,4}(?:-[A-Z]{2,5})?-\d{2,4}-\d{2,4}|\d{1,3}-[A-Z]{3,5}-\d{3,4})\b")


# ------------------------------------------------------------------ parroquias
def parroquia(p: str) -> str:
    """EL SAGRARIO y SAGRARIO son la misma (SmartGob a veces pone el artículo)."""
    t = L.norm(p)
    return re.sub(r"^EL\s+", "", t)


def misma_parroquia(a: str, b: str) -> bool:
    na, nb = parroquia(a), parroquia(b)
    return bool(na and nb) and (na == nb or na.endswith(" " + nb) or nb.endswith(" " + na))


# ------------------------------------------------------------------ códigos
def codigos_en(texto) -> set[str]:
    return set(_codigos_en(str(texto or "")))


@lru_cache(maxsize=50_000)
def _codigos_en(t: str) -> frozenset:
    return frozenset(L.contratos_en(t)) | frozenset(L.convenios_en(t)) | frozenset(L.procesos_en(t))


def normalizar(codigo: str) -> str:
    """Un código escrito de cualquier forma, como lo escribe el programa (convenios con 3 cifras)."""
    c = str(codigo or "").strip().upper()
    hallados = codigos_en(c)
    if len(hallados) == 1:
        return sorted(hallados)[0]
    c = re.sub(r"\s+", "", c)
    m = re.fullmatch(r"(\d{1,3})-([A-Z][A-Z\-]*)-(\d{4})", c)       # 7-PS-2099 = 007-PS-2099 (SmartGob quita ceros)
    return f"{int(m.group(1)):03d}-{m.group(2)}-{m.group(3)}" if m else c


def de_compromiso(c) -> set[str]:
    """Todos los códigos que trae un compromiso de SmartGob (el del contrato y los que dicen sus textos)."""
    out = {normalizar(c.contrato)} if getattr(c, "contrato", "") else set()
    for t in (getattr(c, "descripcion", ""), getattr(c, "desc_cert", ""), getattr(c, "obra", "")):
        out |= codigos_en(t)
    return {x for x in out if x}


@lru_cache(maxsize=200_000)
def _parecido(a: str, b: str) -> bool:
    return _codigo_parecido(a, b)


def sueltos(texto) -> set[str]:
    """Códigos con forma rara que el lector normal no reconoce (p. ej. DA-UEC-226-125, DSA-UEC-2026-092)."""
    return {m.group(1) for m in _RX_CODIGO_SUELTO.finditer(str(texto or "").upper())}


def _partes(codigo: str) -> tuple[str, str, str]:
    """(letras, año, número) de un código: DA-UEC-2026-125 -> (DAUEC, 2026, 125); 003-PSM-2025 -> (PSM, 2025, 3).
    El año es el número que parece año (también uno mal escrito como 226)."""
    letras = re.sub(r"[^A-Z]", "", codigo.upper())
    nums = re.findall(r"\d+", codigo)
    anio = next((n for n in reversed(nums) if re.fullmatch(r"20\d\d|2\d\d", n)), "")
    resto = [n for n in nums if n != anio] or [""]
    return letras, anio, str(int(resto[-1])) if resto[-1] else ""


def parecido(a: str, b: str) -> bool:
    """Ver _codigo_parecido (se recuerda: son siempre los mismos códigos)."""
    return _parecido(a, b)


def _codigo_parecido(a: str, b: str) -> bool:
    """Dos códigos casi iguales por un error de tipeo en SmartGob: DA-UEC-226-125 / DA-UEC-2026-125 (al año le falta
    una cifra) o DSA-UEC-2026-092 / DA-UEC-2026-092 (una letra de más). Mismo número y, si el año está completo en
    los dos, el mismo año (DA-UEC-2026-116 y DA-UEC-2025-116 son contratos distintos). SP-023-PSM-2025 (servicios)
    no se parece a un convenio: tienen otras letras."""
    a, b = a.upper(), b.upper()
    if a == b or not a or not b:
        return False
    la, ya, na = _partes(a)
    lb, yb, nb = _partes(b)
    if not na or na != nb or not ya or not yb:
        return False
    if ya != yb and (len(ya) == len(yb) or SequenceMatcher(None, ya, yb).ratio() < 0.85):
        return False
    if la != lb and (abs(len(la) - len(lb)) > 1 or SequenceMatcher(None, la, lb).ratio() < 0.85):
        return False
    return (la, ya) != (lb, yb)


# ------------------------------------------------------------------ lo que usted confirmó
def _ruta() -> Path:
    from piezas import rutas
    return rutas.carpeta_datos() / "uniones_confirmadas.json"


def leer() -> dict:
    try:
        d = json.loads(_ruta().read_text(encoding="utf-8"))
        return d if isinstance(d, dict) else {}
    except (OSError, ValueError):
        return {}


def guardar(clave: str, respuesta: str, texto: str = "") -> dict:
    """respuesta: «si», «no» o «» (borrar lo dicho)."""
    d = leer()
    if respuesta in ("si", "no"):
        d[clave] = {"respuesta": respuesta, "fecha": dt.datetime.now().strftime("%Y-%m-%d %H:%M"), "que": texto[:300]}
    else:
        d.pop(clave, None)
    r = _ruta()
    r.parent.mkdir(parents=True, exist_ok=True)
    tmp = r.with_suffix(".tmp")
    tmp.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
    tmp.replace(r)
    return d


def clave(c, par: str, obra: str) -> str:
    """Una unión = un compromiso (o certificación) de un año y partida + una obra de su matriz."""
    partida = str(getattr(c, "partida", "")).split(" - ")[0].strip()
    return "|".join([str(getattr(c, "anio", "")), partida, getattr(c, "certificacion", "") or "",
                     getattr(c, "compromiso", "") or "", parroquia(par), L.norm(obra)[:120]])


def clave_retencion(c) -> str:
    return f"RET|{getattr(c, 'anio', '')}|{getattr(c, 'compromiso', '')}|{L.norm(getattr(c, 'partida', ''))[:60]}"


def respuesta(confirmadas: dict, k: str) -> str:
    v = confirmadas.get(k)
    return v.get("respuesta", "") if isinstance(v, dict) else ""
