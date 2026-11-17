"""Leer un convenio Word ya hecho (con cualquier versión) para no volver a escribir lo que se llenó a mano:
número, fecha, barrios, representante, antecedentes, memorando de viabilidad y objetivo general.
"""
from __future__ import annotations

import re
from datetime import date, timedelta
from pathlib import Path

import docx

from .letras import fecha_comparecencia
from .texto import clave

_FECHAS: dict[str, str] = {}


def _fecha_desde_texto(texto: str) -> str:
    """'a los 23 días del mes de noviembre del dos mil veintiséis' -> '2026-11-23'."""
    if not _FECHAS:
        d = date(2024, 1, 1)
        while d.year < 2036:
            _FECHAS[clave(fecha_comparecencia(d.day, d.month, d.year))] = d.isoformat()
            d += timedelta(days=1)
    m = re.search(r"a los .+? del mes de \w+ del [a-záéíóúñ ]+?(?=,)", texto, flags=re.I)
    if not m:
        return ""
    return _FECHAS.get(clave(m.group(0)), "")


def _despues_de_tab(t: str) -> str:
    return re.split(r":", t, maxsplit=1)[1].strip() if ":" in t else ""


def leer_convenio(ruta: str | Path) -> dict:
    doc = docx.Document(str(ruta))
    ps = [p.text.strip() for p in doc.paragraphs]
    r: dict = {"representante": {}}
    texto = "\n".join(ps)

    m = re.search(r"CONVENIO NRO\.\s*(\d+)\s*-\s*[A-ZÁÉÍÓÚÑ]+\s*-\s*(\d{4})", texto)
    if m:
        r["numero"], r["anio"] = m.group(1), m.group(2)
    tit = next((t for t in ps if t.startswith("CONVENIO DE COGESTIÓN ENTRE")), "")
    m = re.search(r"PERTENECIENTES? (?:A LOS BARRIOS|AL BARRIO) (.+?) DE LA PARROQUIA", tit)
    if m:
        r["barrios"] = m.group(1).strip()
    m = re.search(r"DE LA PARROQUIA (.+?) DEL CANTÓN", tit)
    if m:
        r["parroquia"] = m.group(1).strip()
    r["_titulo"] = tit

    comp = next((t for t in ps if t.startswith("En la ciudad de Ibarra")), "")
    r["fecha"] = _fecha_desde_texto(comp)
    m = re.search(r"por otra parte,\s*(el señor|la señora)\s+(.+?)\s+en su calidad", comp)
    if m:
        r["representante"]["tratamiento"] = "señora" if "señora" in m.group(1) else "señor"
        nombre = m.group(2).strip()
        if "___" not in nombre:
            r["representante"]["nombre"] = nombre.upper()

    antecedentes = []
    for t in ps:
        m = re.match(r"^1\.(\d+)\.\s+(.*)$", t, flags=re.S)
        if m and int(m.group(1)) >= 2:
            antecedentes.append(m.group(2).strip())
        m = re.match(r"^1\.\d+\.-\s*Mediante Memorando Nro\.\s*(\S+)", t)
        if m and "Viabilidad" in t and "____" not in m.group(1):
            r["memorando_viabilidad"] = m.group(1)
    if antecedentes:
        r["antecedentes"] = antecedentes

    i = next((k for k, t in enumerate(ps) if t.upper().startswith("OBJETIVO GENERAL")), None)
    if i is not None:
        sig = next((t for t in ps[i + 1:i + 5] if t), "")
        if sig and not sig.upper().startswith("OBJETIVO"):
            r["objetivo_general"] = sig

    i = next((k for k, t in enumerate(ps) if t.startswith("REPRESENTANTE DE LA VIA")), None)
    if i is not None:
        for t in ps[i + 1:i + 9]:
            if t.startswith("Calle"):
                r["representante"]["calle"] = _despues_de_tab(t)
            elif t.startswith("Teléfono"):
                r["representante"]["telefono"] = _despues_de_tab(t)
            elif t.startswith("Mail"):
                r["representante"]["correo"] = _despues_de_tab(t)
            elif t.startswith("CLÁUSULA"):
                break
    m = re.search(r"C\.C\.\s*([0-9]{10,13})", texto)
    if m:
        r["representante"]["cedula"] = m.group(1)
    return r


def titulo_de(ruta: str | Path) -> str:
    """El título del convenio (sin leer el resto del Word)."""
    doc = docx.Document(str(ruta))
    for p in doc.paragraphs[:40]:
        t = p.text.strip()
        if t.startswith("CONVENIO DE COGESTIÓN ENTRE"):
            return t
    return ""


def clave_via(titulo: str) -> str:
    """Lo que identifica a un convenio: la vía y la parroquia del título (los barrios pueden cambiar)."""
    m = re.search(r"Y LOS MORADORES (.+?)(?:,| DE LA PARROQUIA)", titulo)
    p = re.search(r"DE LA PARROQUIA (.+?) DEL CANT", titulo)
    if not m:
        return ""
    return clave(m.group(1)) + "|" + (clave(p.group(1)) if p else "")


def es_del_mismo_dtc(convenio: dict, via: str) -> bool:
    """El convenio corresponde a la vía del DTC si su título la nombra."""
    return bool(via) and clave(via) in clave(convenio.get("_titulo", ""))


def aplicar(d: dict, convenio: dict, nombre_word: str) -> list[str]:
    """Pone en d lo que el convenio Word tenía lleno. Devuelve los nombres de lo que se trajo."""
    traido = []
    for k in ("numero", "anio", "fecha", "barrios", "parroquia", "memorando_viabilidad", "objetivo_general"):
        if convenio.get(k):
            d[k] = convenio[k]
            traido.append(k)
    if convenio.get("antecedentes"):
        d["antecedentes"] = convenio["antecedentes"]
        traido.append("antecedentes")
    for k, v in convenio.get("representante", {}).items():
        if v:
            d.setdefault("representante", {})[k] = v
            traido.append("representante." + k)
    d["_importado_de"] = nombre_word
    return traido
