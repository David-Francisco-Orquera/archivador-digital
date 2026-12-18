"""¿Hubo surebet en una lectura? Usa buscar_arbitrajes del Buscador de arbitraje, partido por partido,
y además dice qué tan cerca se estuvo cuando no hubo (la mejor suma de 1/cuota de cada mercado)."""
from __future__ import annotations

import datetime as dt
from dataclasses import dataclass

from app.nucleo import RESULTADOS, Arbitraje, buscar_arbitrajes, tipo_mercado

from .oddsapi import Partido

UTC = dt.timezone.utc
SIEMPRE = dt.datetime(1970, 1, 1, tzinfo=UTC)   # para que no descarte partidos ya empezados (medio tiempo)


def fase(momento: dt.datetime, inicio: dt.datetime | None) -> tuple[str, int | None]:
    """Nombre del momento del partido y minutos desde el inicio (negativo = antes)."""
    if not inicio:
        return "sin hora", None
    m = int((momento - inicio).total_seconds() // 60)
    if m < -120:
        return "previa", m
    if m < 0:
        return "antes del inicio", m
    if m < 46:
        return "primer tiempo", m
    if m <= 64:
        return "medio tiempo", m
    if m <= 120:
        return "segundo tiempo", m
    return "terminado", m


@dataclass
class Resultado:
    partido: Partido
    momento: dt.datetime
    fase: str
    minuto: int | None
    surebets: list[Arbitraje]
    mejor_mercado: str = ""
    mejor_suma: float = 0.0          # la más baja; < 1 = surebet

    @property
    def mejor_pct(self) -> float:
        return (1 / self.mejor_suma - 1) * 100 if self.mejor_suma else 0.0


def mejor_suma(p: Partido) -> tuple[str, float]:
    """El mercado más cercano a surebet: mejor cuota de cada resultado entre todas las casas."""
    mejor = ("", 0.0)
    mercados = {m for e in p.eventos for m in e.cuotas}
    for mercado in mercados:
        necesarios = RESULTADOS.get(tipo_mercado(mercado))
        if not necesarios:
            continue
        tops = {}
        for e in p.eventos:
            for r, c in e.cuotas.get(mercado, {}).items():
                tops[r] = max(tops.get(r, 0), c)
        if all(r in tops for r in necesarios):
            s = sum(1 / tops[r] for r in necesarios)
            if not mejor[1] or s < mejor[1]:
                mejor = (mercado, s)
    return mejor


def analizar(partidos: list[Partido], momento: dt.datetime, monto: float = 100.0,
             max_segundos_cuota: int = 120) -> list[Resultado]:
    resultados = []
    for p in partidos:
        f, minuto = fase(momento, p.inicio)
        arbs = buscar_arbitrajes(p.eventos, monto=monto, ahora=SIEMPRE) if len(p.eventos) >= 2 else []
        for a in arbs:
            viejas = []
            for ap in a.apuestas:
                cuando = p.actualizada.get(ap.casa)
                if cuando and (momento - cuando).total_seconds() > max_segundos_cuota:
                    viejas.append(f"{ap.casa} ({int((momento - cuando).total_seconds())} s)")
            if viejas:
                aviso = "cuota sin actualizar hace rato en " + ", ".join(viejas) + ": puede que ya no existiera"
                a.revisar = "; ".join(x for x in (a.revisar, aviso) if x)
        mm, ms = mejor_suma(p)
        resultados.append(Resultado(p, momento, f, minuto, arbs, mm, ms))
    return resultados
