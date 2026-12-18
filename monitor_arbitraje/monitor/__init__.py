"""Monitor de arbitraje: programa de SERVIDOR (Linux, sin ventana) que corre 24/7.

Graba las cuotas de las casas antes de cada partido y en el medio tiempo, con fecha y hora, y después
arma un informe que dice si hubo o no una apuesta con arbitraje (surebet) que se pudo hacer.
Solo lee y anota: nunca inicia sesión en una casa ni apuesta.

Usa el corazón del Buscador de arbitraje (buscador_arbitraje/app/nucleo.py: juntar partidos y calcular
la surebet) y las piezas de la biblioteca (excel, textos), sin copiarlos.
"""
from __future__ import annotations

import sys
from pathlib import Path

NOMBRE = "Monitor de arbitraje"
VERSION = "1.0"

AQUI = Path(__file__).resolve().parent          # .../monitor_arbitraje/monitor
CARPETA = AQUI.parent                            # .../monitor_arbitraje


def _rutas_compartidas() -> None:
    """Hace importables `piezas` (biblioteca) y `app` (Buscador de arbitraje) desde el repo."""
    for raiz in (CARPETA.parent, CARPETA.parent.parent):
        if (raiz / "biblioteca" / "piezas").is_dir() and (raiz / "buscador_arbitraje" / "app").is_dir():
            for p in (raiz / "biblioteca", raiz / "buscador_arbitraje"):
                if str(p) not in sys.path:
                    sys.path.insert(0, str(p))
            return
    raise ImportError("No encuentro biblioteca/piezas ni buscador_arbitraje/app junto a monitor_arbitraje")


_rutas_compartidas()
