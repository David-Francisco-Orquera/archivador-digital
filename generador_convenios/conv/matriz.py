"""Matriz de actas compromiso (Excel): parroquia, calle y representante. Se busca la calle del DTC por parecido."""
from __future__ import annotations

import re
from pathlib import Path

from .texto import clave, espacios

PALABRAS_VACIAS = {"CALLE", "DE", "LA", "EL", "LOS", "LAS", "DEL", "DESDE", "HASTA", "ENTRE", "Y", "A", "AL",
                   "TRAMO", "FIN", "VIA", "PARROQUIA", "PASAJE", "AV", "AVENIDA", "CARRERA", "S", "N"}


def leer_matriz(ruta: str | Path) -> list[dict]:
    import openpyxl
    wb = openpyxl.load_workbook(str(ruta), data_only=True, read_only=True)
    filas = []
    for ws in wb.worksheets:
        cols = None
        parroquia_seccion = ""
        for fila in ws.iter_rows(values_only=True):
            valores = [espacios(str(v)) if v is not None else "" for v in fila]
            claves = [clave(v) for v in valores]
            if "CALLE" in claves and "REPRESENTANTE" in claves:
                cols = {c: i for i, c in enumerate(claves) if c}
                continue
            if cols is None:
                continue
            no_vacios = [v for v in valores if v]
            if len(no_vacios) == 1 and clave(no_vacios[0]).startswith("PARROQUIA"):
                parroquia_seccion = re.sub(r"(?i)^parroquia\s+", "", no_vacios[0])
                continue
            calle = valores[cols["CALLE"]] if cols.get("CALLE") is not None else ""
            rep = valores[cols["REPRESENTANTE"]] if cols.get("REPRESENTANTE") is not None else ""
            if not calle:
                continue
            filas.append({"numero": valores[cols["NUMERO"]] if "NUMERO" in cols else "",
                          "parroquia": (valores[cols["PARROQUIA"]] if "PARROQUIA" in cols else "") or parroquia_seccion,
                          "calle": calle, "representante": rep, "hoja": ws.title})
    return filas


def _palabras(texto: str) -> set[str]:
    return {w for w in clave(texto).split() if w not in PALABRAS_VACIAS and (len(w) > 1 or w.isdigit())}


GENERICAS = {"CALLE", "PASAJE", "SIN", "NOMBRE", "SN", "AV", "AVENIDA", "CARRERA", "TRAMO", "FIN", "TOPE",
             "LADO", "VIA", "SECTOR", "BARRIO", "INGRESO", "ENTRADA", "DESDE", "HASTA", "ENTRE", "CALLES"}


def _peso(w: str) -> float:
    """Las palabras de relleno (CALLE, PASAJE SIN NOMBRE, DESDE…) valen poco: lo que distingue una
    calle de otra son los nombres propios."""
    return 0.15 if w in GENERICAS else 1.0


def puntaje(via_dtc: str, calle_matriz: str, parroquia_dtc: str = "", parroquia_matriz: str = "") -> float:
    from difflib import SequenceMatcher
    a, b = _palabras(via_dtc), _palabras(calle_matriz)
    if not a or not b:
        return 0.0

    def cobertura(origen, destino):
        total = sum(_peso(w) for w in origen)
        hallado = 0.0
        for w in origen:
            if w in destino:
                hallado += _peso(w)
            elif not w.isdigit() and any(SequenceMatcher(None, w, x).ratio() >= 0.8 for x in destino):
                hallado += 0.8 * _peso(w)  # CORDOVA / CORDOBA
        return hallado / total if total else 0.0

    p = cobertura(b, a) * 0.6 + cobertura(a, b) * 0.4
    # un número suelto distinto (TRAMO 1 / TRAMO 2, PASAJE SIN NOMBRE 4) descarta la fila
    na, nb = {w for w in a if w.isdigit()}, {w for w in b if w.isdigit()}
    if na and nb and not (na & nb):
        p *= 0.6
    if parroquia_dtc and parroquia_matriz and clave(parroquia_dtc) in clave(parroquia_matriz):
        p += 0.05
    return round(min(p, 1.0), 3)


def candidatos(filas: list[dict], via_dtc: str, parroquia_dtc: str = "", numero_dtc: str = "", n: int = 5):
    salida = []
    for f in filas:
        s = puntaje(via_dtc, f["calle"], parroquia_dtc, f["parroquia"])
        if numero_dtc and f["numero"] and str(f["numero"]).split(".")[0] == numero_dtc:
            s += 0.3  # el número del DTC ("77 CALLE RIO PLATA") coincide con el de la matriz
        salida.append((round(s, 3), f))
    salida.sort(key=lambda x: -x[0])
    return [dict(f, puntaje=s) for s, f in salida[:n] if s > 0.2]
