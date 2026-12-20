"""¿Hubo surebet en una lectura? Junta el mismo partido entre todas las casas leídas (las internacionales
de The Odds API y, si llegaron, las de Ecuador que manda el grabador) con `agrupar` y `buscar_arbitrajes`
del Buscador de arbitraje, y dice qué tan cerca se estuvo cuando no hubo."""
from __future__ import annotations

import datetime as dt
from dataclasses import dataclass

from app.nucleo import RESULTADOS, Arbitraje, Evento, agrupar, buscar_arbitrajes, tipo_mercado
from piezas.textos import clave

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


# Para que "soccer_epl" (The Odds API) y "Fútbol" (casas de Ecuador) cuenten como el mismo deporte.
DEPORTES = [("FUTBOL", ("SOCCER", "FUTBOL", "FOOTBALL")), ("BALONCESTO", ("BASKETBALL", "BALONCESTO", "BASQUET")),
            ("TENIS", ("TENNIS", "TENIS")), ("BEISBOL", ("BASEBALL", "BEISBOL")), ("VOLEIBOL", ("VOLLEYBALL", "VOLEI")),
            ("FUTBOL AMERICANO", ("AMERICANFOOTBALL", "AMERICANO")), ("HOCKEY", ("ICEHOCKEY", "HOCKEY")),
            ("MMA", ("MMA", "UFC")), ("BOXEO", ("BOXING", "BOXEO"))]


def deporte_comun(texto: str) -> str:
    k = clave(texto).replace(" ", "")
    for nombre, pistas in reversed(DEPORTES):       # "americanfootball" antes que "football"
        if any(k.startswith(x) or x in k for x in pistas):
            return nombre
    return clave(texto)


@dataclass
class Resultado:
    partido: Partido
    momento: dt.datetime
    fase: str
    minuto: int | None
    surebets: list[Arbitraje]
    mejor_mercado: str = ""
    mejor_suma: float = 0.0          # la más baja; < 1 = surebet
    sin_ganancia: int = 0            # surebets que con los montos redondeados ya no ganan (se descartan)

    @property
    def mejor_pct(self) -> float:
        return (1 / self.mejor_suma - 1) * 100 if self.mejor_suma else 0.0


def mejor_suma(eventos: list[Evento], girados: set[int] | None = None) -> tuple[str, float]:
    """El mercado más cercano a surebet: mejor cuota de cada resultado entre todas las casas."""
    mejor = ("", 0.0)
    for mercado in {m for e in eventos for m in e.cuotas}:
        necesarios = RESULTADOS.get(tipo_mercado(mercado))
        if not necesarios:
            continue
        tops: dict[str, float] = {}
        for i, e in enumerate(eventos):
            for r, c in e.cuotas.get(mercado, {}).items():
                if girados and i in girados and tipo_mercado(mercado) != "TOTAL":
                    r = {"1": "2", "2": "1"}.get(r, r)
                tops[r] = max(tops.get(r, 0), c)
        if all(r in tops for r in necesarios):
            s = sum(1 / tops[r] for r in necesarios)
            if not mejor[1] or s < mejor[1]:
                mejor = (mercado, s)
    return mejor


def analizar(partidos: list[Partido], momento: dt.datetime, monto: float = 100.0, max_segundos_cuota: int = 120,
             extra: list[Partido] | None = None, momento_extra: dt.datetime | None = None) -> list[Resultado]:
    """`partidos`: una lectura. `extra`: partidos de casas de Ecuador leídos cerca de esa hora (momento_extra).
    Con `extra`, solo cuentan las surebets que usan al menos una casa de `partidos` (las que son solo de Ecuador
    ya salen en la lectura del grabador)."""
    duenio: dict[int, Partido] = {}
    cuando: dict[int, dt.datetime | None] = {}
    eventos: list[Evento] = []
    for p in partidos:
        for ev in p.eventos:
            duenio[id(ev)], cuando[id(ev)] = p, p.actualizada.get(ev.casa)
            eventos.append(ev)
    propias = {e.casa for e in eventos}
    for p in extra or []:
        for ev in p.eventos:
            duenio[id(ev)], cuando[id(ev)] = p, momento_extra
            eventos.append(ev)
    for ev in eventos:
        ev.deporte = deporte_comun(ev.deporte)
    resultados = []
    for g in agrupar(eventos):
        # el partido "principal" es el de la lectura (nombres e id de The Odds API) si está
        p = next((duenio[id(e)] for e in g.eventos if e.casa in propias), duenio[id(g.base)])
        p = Partido(p.id, p.liga, p.local, p.visita, p.inicio, g.eventos)
        f, minuto = fase(momento, p.inicio)
        arbs = buscar_arbitrajes(g.eventos, monto=monto, ahora=SIEMPRE, solo_con_ganancia=False)
        perdidas = [a for a in arbs if a.ganancia <= 0]   # David: si al redondear no queda ganancia, no sirve
        arbs = [a for a in arbs if a.ganancia > 0]
        if extra:
            arbs = [a for a in arbs if any(x.casa in propias for x in a.apuestas)]
        for a in arbs:
            viejas = []
            for ap in a.apuestas:
                ev = next((e for e in g.eventos if e.casa == ap.casa), None)
                t = cuando.get(id(ev)) if ev else None
                if t and abs((momento - t).total_seconds()) > max_segundos_cuota:
                    viejas.append(f"{ap.casa} ({int(abs((momento - t).total_seconds()))} s)")
            if viejas:
                aviso = "cuotas de distinta hora: " + ", ".join(viejas) + " de diferencia; puede que no coincidieran"
                a.revisar = "; ".join(x for x in (a.revisar, aviso) if x)
        mm, ms = mejor_suma(g.eventos, g.girados)
        resultados.append(Resultado(p, momento, f, minuto, arbs, mm, ms, len(perdidas)))
    return resultados
