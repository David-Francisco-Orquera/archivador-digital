"""La lógica del programa, SIN ventana (así se prueba con pytest). Aquí va lo propio de cada programa;
todo lo común se toma de piezas/."""
from __future__ import annotations

import re
from pathlib import Path

from piezas import excel, textos
from piezas.leer_documentos import leer

CEDULA = re.compile(r"\b\d{10}\b")


def procesar(t, rutas: list[str]) -> list[dict]:
    """Corre en segundo plano (t = Trabajador: t.avisar / t.parar). Una fila por archivo."""
    filas = []
    for i, ruta in enumerate(rutas, start=1):
        if t is not None:
            if t.parar:
                break
            t.avisar(i, len(rutas), Path(ruta).name)
        d = leer(ruta)
        try:
            texto = "" if d.error else d.inicio(2)
        finally:
            d.cerrar()
        cedulas = CEDULA.findall(texto)
        ced = cedulas[0] if cedulas else ""
        filas.append({"archivo": Path(ruta).name, "tipo": d.tipo, "hojas": d.total_hojas, "cedula": ced,
                      "revisar": d.error or textos.problema_cedula(ced)})
    return filas


def guardar_excel(filas: list[dict], ruta) -> Path:
    cols = [("Archivo", 40), ("Tipo", 18), ("Hojas", 8), ("Cédula", 13), ("Revisar", 45)]
    datos = [[f["archivo"], f["tipo"], f["hojas"], f["cedula"], f["revisar"]] for f in filas]
    amarillas = {(i, 4) for i, f in enumerate(filas) if f["revisar"]}
    return excel.guardar([excel.Hoja("Resultado", cols, datos, amarillas=amarillas)], ruta)
