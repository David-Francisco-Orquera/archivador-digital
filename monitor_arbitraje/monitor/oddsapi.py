"""Lector de The Odds API (https://the-odds-api.com). Es una API pagada por uso, hecha para esto:
no hay que leer páginas de las casas ni saltar bloqueos.

Costo: cada lectura de una liga cuesta (mercados x regiones) créditos; /sports y /events no cuestan.
Una lectura de una liga trae TODOS sus partidos: los que vienen y los que se están jugando.
"""
from __future__ import annotations

import datetime as dt
import json
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field

from app.nucleo import Evento, mercado_total, texto_a_fecha

BASE = "https://api.the-odds-api.com/v4"
AGENTE = "MonitorArbitraje/1.0 (solo lectura)"


@dataclass
class Respuesta:
    datos: object
    restantes: int | None = None
    usados: int | None = None


@dataclass
class Partido:
    """Un partido de una lectura: sus cuotas en cada casa y cuándo actualizó cada casa."""
    id: str
    liga: str
    local: str
    visita: str
    inicio: dt.datetime | None
    eventos: list[Evento] = field(default_factory=list)            # uno por casa
    actualizada: dict[str, dt.datetime] = field(default_factory=dict)   # casa -> última actualización


class ErrorApi(Exception):
    pass


def pedir(ruta: str, clave: str, **param) -> Respuesta:
    q = {"apiKey": clave, **{k: v for k, v in param.items() if v not in (None, "")}}
    url = f"{BASE}{ruta}?{urllib.parse.urlencode(q)}"
    req = urllib.request.Request(url, headers={"User-Agent": AGENTE, "Accept": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            datos = json.loads(r.read().decode("utf-8"))
            h = r.headers
    except urllib.error.HTTPError as e:
        cuerpo = e.read().decode("utf-8", "replace")[:300]
        if e.code == 401:
            raise ErrorApi("La clave de The Odds API no es válida o se acabaron los créditos del mes. " + cuerpo)
        if e.code == 429:
            raise ErrorApi("The Odds API pide ir más despacio (429).")
        raise ErrorApi(f"The Odds API respondió {e.code}: {cuerpo}")
    except (urllib.error.URLError, TimeoutError, OSError) as e:
        raise ErrorApi(f"Sin conexión con The Odds API: {e}")

    def num(k):
        try:
            return int(float(h.get(k)))
        except (TypeError, ValueError):
            return None
    return Respuesta(datos, num("x-requests-remaining"), num("x-requests-used"))


def ligas(clave: str) -> Respuesta:
    return pedir("/sports", clave, all="false")


def partidos_programados(clave: str, liga: str) -> Respuesta:
    """Lista de partidos de la liga (gratis, sin cuotas)."""
    return pedir(f"/sports/{liga}/events", clave, dateFormat="iso")


def cuotas(clave: str, liga: str, regiones: list[str], mercados: list[str]) -> Respuesta:
    return pedir(f"/sports/{liga}/odds", clave, regions=",".join(regiones), markets=",".join(mercados),
                 oddsFormat="decimal", dateFormat="iso")


def convertir(datos: list, liga: str, casas_permitidas: list[str] | None = None) -> list[Partido]:
    """Respuesta de /odds -> partidos con un Evento por casa (forma que entiende el Buscador de arbitraje)."""
    permitidas = {c.lower() for c in casas_permitidas or []}
    partidos = []
    for p in datos or []:
        if not isinstance(p, dict):
            continue
        local, visita = p.get("home_team") or "", p.get("away_team") or ""
        if not local or not visita:
            continue
        inicio = texto_a_fecha(str(p.get("commence_time", "")))
        par = Partido(str(p.get("id", "")), liga, local, visita, inicio)
        for b in p.get("bookmakers") or []:
            casa = b.get("title") or b.get("key") or ""
            if permitidas and casa.lower() not in permitidas and str(b.get("key", "")).lower() not in permitidas:
                continue
            ev = Evento(casa=casa, deporte=p.get("sport_title") or liga, local=local, visita=visita,
                        inicio=inicio, liga=p.get("sport_title", ""))
            fechas = [texto_a_fecha(str(b.get("last_update", "")))]
            for m in b.get("markets") or []:
                fechas.append(texto_a_fecha(str(m.get("last_update", ""))))
                salidas = m.get("outcomes") or []
                if m.get("key") == "h2h":
                    tipo = "1X2" if any(o.get("name") == "Draw" for o in salidas) else "GANADOR"
                    for o in salidas:
                        r = {local: "1", visita: "2", "Draw": "X"}.get(o.get("name"))
                        if r:
                            ev.poner(tipo, r, o.get("price"))
                elif m.get("key") == "totals":
                    for o in salidas:
                        r = {"Over": "MAS", "Under": "MENOS"}.get(o.get("name"))
                        if r and o.get("point") is not None:
                            ev.poner(mercado_total(o["point"]), r, o.get("price"))
            if ev.cuotas:
                par.eventos.append(ev)
                buenas = [f for f in fechas if f]
                if buenas:
                    par.actualizada[casa] = max(buenas)
        if par.eventos:
            partidos.append(par)
    return partidos
