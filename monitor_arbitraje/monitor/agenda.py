"""Qué ligas hay que leer AHORA: la liga de cada partido que llegó a uno de sus momentos
(24 h antes, 1 h antes, al inicio, medio tiempo). Una lectura trae todos los partidos de la liga,
así que varias citas de la misma liga a la misma hora cuestan una sola lectura."""
from __future__ import annotations

import datetime as dt

from .base import Base, fecha


def pendientes(base: Base, momentos: dict[str, int], ahora: dt.datetime,
               tolerancia_min: int = 4) -> dict[str, list[tuple[str, str]]]:
    """{liga: [(evento_id, fase), ...]} de las fotos que tocan ahora y no se han tomado."""
    antes = max(-min(momentos.values()), 0) + 60
    despues = max(max(momentos.values()), 0) + 60
    tocan: dict[str, list[tuple[str, str]]] = {}
    for p in base.programados(ahora - dt.timedelta(minutes=despues), ahora + dt.timedelta(minutes=antes)):
        inicio = fecha(p["inicio"])
        for nombre, minutos in momentos.items():
            cita = inicio + dt.timedelta(minutes=minutos)
            # la previa de 24 h puede tomarse con atraso (partidos que se anuncian tarde); las demás no
            margen = dt.timedelta(minutes=(23 * 60) if minutos <= -720 else tolerancia_min)
            if cita <= ahora <= cita + margen and not base.hecho(p["id"], nombre):
                tocan.setdefault(p["liga"], []).append((p["id"], nombre))
    return tocan


def vencidas(base: Base, momentos: dict[str, int], ahora: dt.datetime, tolerancia_min: int = 4) -> list:
    """Citas que ya pasaron sin foto (servidor apagado, sin créditos): se marcan para no insistir."""
    out = []
    for p in base.programados(ahora - dt.timedelta(days=2), ahora):
        inicio = fecha(p["inicio"])
        for nombre, minutos in momentos.items():
            margen = (23 * 60) if minutos <= -720 else tolerancia_min
            if inicio + dt.timedelta(minutes=minutos + margen) < ahora and not base.hecho(p["id"], nombre):
                out.append((p["id"], nombre))
    return out
