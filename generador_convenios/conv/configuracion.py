"""Datos que cambian pocas veces (se editan en la pantalla Configuración, archivo datos/configuracion.json)."""
from __future__ import annotations

import json

from .rutas import carpeta_datos

POR_DEFECTO = {
    "sufijo_numero": "DPCYG",
    "alcalde_comparecencia": "el Ing. Álvaro Ramiro Castillo Aguirre MBA.",
    "alcalde_firma": "ING. ÁLVARO CASTILLO AGUIRRE MBA.",
    "director_obras": "el Ing. Christian Vivero Erazo, Director de Obras Públicas",
    "correo_gad": "emiranda@ibarra.gob.ec",
    "elaborado_por": "Msc. Vanessa Morejón",
    "revisado_por": "Ing. Jairo Pérez",
    "aprobado_por": "Mgtr. Hugo Realpe",
    "carpeta_salida": "",
}


def cargar() -> dict:
    ruta = carpeta_datos() / "configuracion.json"
    datos = dict(POR_DEFECTO)
    if ruta.exists():
        try:
            datos.update(json.loads(ruta.read_text(encoding="utf-8")))
        except (OSError, ValueError):
            pass
    return datos


def guardar(datos: dict) -> None:
    ruta = carpeta_datos() / "configuracion.json"
    limpio = {k: datos.get(k, v) for k, v in POR_DEFECTO.items()}
    ruta.write_text(json.dumps(limpio, ensure_ascii=False, indent=2), encoding="utf-8")
