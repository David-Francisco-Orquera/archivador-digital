"""Lector general: busca partidos con cuotas en cualquier JSON que cargue la página de una casa.

Sirve para casas que todavía no tienen lector propio. Solo toma lo que se reconoce con seguridad:
dos equipos con nombre, y un grupo completo de cuotas 1-X-2 (o 1-2) con números de cuota válidos.
Lo que encuentra va marcado como "lector general" para que se confirme en la casa antes de apostar.
"""
from __future__ import annotations

import datetime as dt
import json
import re

from .nucleo import Evento, texto_a_fecha

# Respuestas que no son de cuotas (contadores de visitas, publicidad, errores): se descartan.
RASTREADORES = re.compile(
    r"fpjs\.io|fingerprint|amplitude|google-analytics|googletagmanager|analytics\.|doubleclick|facebook|"
    r"hotjar|clarity\.ms|sentry|segment\.(io|com)|mixpanel|onesignal|intercom|zendesk|livechat|tawk\.to|"
    r"newrelic|datadog|optimizely|branch\.io|appsflyer|cloudflareinsights|yandex|tiktok|bing\.com", re.I)

CLAVES_LOCAL = ("home", "hometeam", "home_team", "local", "team1", "teama", "participant1", "competitor1", "equipo1")
CLAVES_VISITA = ("away", "awayteam", "away_team", "visitante", "visita", "team2", "teamb", "participant2",
                 "competitor2", "equipo2")
CLAVES_NOMBRE = ("name", "nombre", "description", "descripcion", "eventname", "event_name", "title", "titulo", "n")
CLAVES_CUOTA = ("price", "odd", "odds", "odd_value", "oddvalue", "value", "valor", "coef", "coefficient", "cuota",
                "decimal", "rate", "v")
CLAVES_SALIDA = ("name", "nombre", "label", "outcome", "selection", "seleccion", "type", "tipo", "code", "codigo",
                 "short", "n", "pick", "result")
CLAVES_INICIO = ("startdate", "start_date", "starttime", "start_time", "start", "date", "fecha", "kickoff",
                 "eventdate", "event_date", "begin", "datetime", "hora", "time")
SEPARA = re.compile(r"\s+(?:vs\.?|v\.?|x|-|–|—|@)\s+", re.I)
EMPATE = {"x", "empate", "draw", "tie", "e"}


def es_rastreador(url: str) -> bool:
    return bool(RASTREADORES.search(url or ""))


def _cuota(v) -> float | None:
    try:
        c = float(str(v).replace(",", "."))
    except (TypeError, ValueError):
        return None
    return c if 1.01 <= c <= 200 else None


def _campo(d: dict, claves) -> object:
    baja = {str(k).lower(): v for k, v in d.items()}
    for k in claves:
        if k in baja and baja[k] not in (None, ""):
            return baja[k]
    return None


def _texto(v) -> str:
    if isinstance(v, dict):
        v = _campo(v, CLAVES_NOMBRE)
    return v.strip() if isinstance(v, str) else ""


def _equipos(d: dict) -> tuple[str, str] | None:
    local, visita = _texto(_campo(d, CLAVES_LOCAL)), _texto(_campo(d, CLAVES_VISITA))
    if local and visita:
        return local, visita
    for k in ("competitors", "participants", "teams", "equipos", "competidores"):
        lista = _campo(d, (k,))
        if isinstance(lista, list) and len(lista) == 2:
            a, b = _texto(lista[0]), _texto(lista[1])
            if a and b:
                return a, b
    nombre = _texto(_campo(d, CLAVES_NOMBRE))
    partes = SEPARA.split(nombre) if nombre else []
    if len(partes) == 2 and all(len(p.strip()) > 1 for p in partes):
        return partes[0].strip(), partes[1].strip()
    return None


def _inicio(d: dict) -> dt.datetime | None:
    v = _campo(d, CLAVES_INICIO)
    if isinstance(v, (int, float)) and v > 1e9:          # segundos o milisegundos desde 1970
        return dt.datetime.fromtimestamp(v / 1000 if v > 1e11 else v, dt.timezone.utc)
    if isinstance(v, str):
        try:
            return texto_a_fecha(v)
        except (ValueError, TypeError):
            return None
    return None


def _salidas(lista: list, local: str, visita: str) -> dict[str, float] | None:
    """Una lista de 3 (o 2) cuotas -> {"1":..,"X":..,"2":..}. Solo si cada una se reconoce sin duda."""
    if not (2 <= len(lista) <= 3) or not all(isinstance(x, dict) for x in lista):
        return None
    res = {}
    for x in lista:
        c = _cuota(_campo(x, CLAVES_CUOTA))
        n = str(_campo(x, CLAVES_SALIDA) or "").strip().lower()
        if c is None or not n:
            return None
        if n in ("1", "home", "local") or n == local.lower():
            r = "1"
        elif n in EMPATE:
            r = "X"
        elif n in ("2", "away", "visitante", "visita") or n == visita.lower():
            r = "2"
        else:
            return None
        if r in res:
            return None
        res[r] = c
    if set(res) == {"1", "X", "2"} or (len(lista) == 2 and set(res) == {"1", "2"}):
        return res
    return None


def _buscar_cuotas(nodo, local, visita, profundidad=0) -> dict[str, float] | None:
    """El primer grupo de cuotas completo que cuelga del partido (no baja más de 4 niveles)."""
    if profundidad > 4:
        return None
    if isinstance(nodo, list):
        r = _salidas(nodo, local, visita)
        if r:
            return r
        for x in nodo[:60]:
            r = _buscar_cuotas(x, local, visita, profundidad + 1)
            if r:
                return r
    elif isinstance(nodo, dict):
        for v in nodo.values():
            if isinstance(v, (list, dict)):
                r = _buscar_cuotas(v, local, visita, profundidad + 1)
                if r:
                    return r
    return None


def leer_json(datos, casa: str, limite: int = 5000) -> list[Evento]:
    eventos, pila, vistos = [], [datos], 0
    while pila and vistos < 200000:
        nodo = pila.pop()
        vistos += 1
        if isinstance(nodo, list):
            pila.extend(nodo)
            continue
        if not isinstance(nodo, dict):
            continue
        eq = _equipos(nodo)
        if eq:
            cuotas = _buscar_cuotas(nodo, *eq)
            if cuotas:
                mercado = "1X2" if "X" in cuotas else "GANADOR"
                e = Evento(casa=casa, deporte=str(_texto(_campo(nodo, ("sport", "sportname", "deporte"))) or ""),
                           local=eq[0], visita=eq[1], inicio=_inicio(nodo), general=True)
                for r, c in cuotas.items():
                    e.poner(mercado, r, c)
                eventos.append(e)
                if len(eventos) >= limite:
                    break
                continue          # lo de adentro ya es de este partido
        pila.extend(v for v in nodo.values() if isinstance(v, (list, dict)))
    return eventos


def textos_json(cuerpo: str) -> list:
    """Un cuerpo capturado -> lista de JSON (también mensajes en vivo tipo SignalR, separados por \\x1e)."""
    salida = []
    for parte in (cuerpo or "").split("\x1e"):
        parte = parte.strip()
        if parte[:1] in "{[":
            try:
                salida.append(json.loads(parte))
            except ValueError:
                pass
    return salida
