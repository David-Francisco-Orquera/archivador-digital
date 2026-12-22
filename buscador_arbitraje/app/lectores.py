"""Lectores de cuotas: uno por tipo de plataforma. Solo leen lo que la página pública de cada casa
muestra a cualquier visitante: sin cuenta, sin iniciar sesión y sin saltar bloqueos.

- "altenar": casas cuya sección de deportes es de Altenar (Bet593 usa la ruta /altenar).
  SIN PROBAR desde una PC en Ecuador: la primera vez, el programa guarda lo que respondió cada casa
  en Documentos\\Buscador de arbitraje\\respuestas para poder ajustar el lector.
- "archivo": cuotas copiadas a mano en CSV (carpeta cuotas_manuales). Sirve para probar y para casas
  que todavía no tienen lector.
- "pendiente": casa anotada, todavía sin lector.

Las casas se configuran en Documentos\\Buscador de arbitraje\\datos\\casas.json (se crea solo).
"""
from __future__ import annotations

import csv
import datetime as dt
import json
import re
import time
import urllib.error
import urllib.parse
import urllib.request
import urllib.robotparser
from pathlib import Path

from piezas import rutas
from piezas.textos import clave

from .nucleo import ALTENAR_DEPORTES, ECUADOR, Evento, mercado_total, texto_a_fecha

AGENTE = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) BuscadorArbitraje/1.0 (solo lectura)"
ESPERA_MINIMA = 60          # segundos entre una lectura por internet y la siguiente
PAUSA_ENTRE_CASAS = 2       # segundos entre casa y casa

VERSION_CASAS = 6
CASAS_INICIALES = [
    {"casa": "Bet593", "tipo": "navegador", "activa": True, "pagina": "https://bet593.ec/altenar#/sport/66",
     "pagina_vivo": "https://bet593.ec/altenar#/live",
     "paginas_extra": ["https://bet593.ec/altenar#/sport/67", "https://bet593.ec/altenar#/sport/68"],
     "nota": "Abre su lista de fútbol (plataforma Altenar) y luego los otros deportes. La página en vivo la usa el grabador (SIN PROBAR)."},
    {"casa": "Ecuabet", "tipo": "navegador", "activa": True, "pagina": "https://ecuabet.com/deportes", "ir_a_deportes": False,
     "pagina_vivo": "https://ecuabet.com/deportes#/live",
     "nota": "Plataforma Altenar. Sin cuenta solo muestra los partidos destacados (de todos los deportes). En vivo: SIN PROBAR."},
    {"casa": "Sportbet", "tipo": "navegador", "activa": True, "pagina": "https://sportbet.ec/es/sport/sports/?sport=1",
     "pagina_vivo": "https://sportbet.ec/es/sport/live/",
     "nota": "Sus datos vienen cifrados: el programa lee las cuotas que muestra la pantalla. En vivo: SIN PROBAR."},
    {"casa": "Latribet", "tipo": "navegador", "activa": True, "pagina": "https://latribet.ec/es-es/deportes/futbol-66",
     "paginas_extra": ["https://latribet.ec/es-es/deportes/baloncesto-67", "https://latribet.ec/es-es/deportes/tenis-68"],
     "nota": "Plataforma Altenar. Otros deportes: SIN PROBAR."},
    {"casa": "Doradobet", "tipo": "navegador", "activa": True, "pagina": "https://doradobet.com/ec/deportes",
     "nota": "Plataforma Altenar. Su página general trae varios deportes."},
    {"casa": "Forbet", "tipo": "navegador", "activa": True, "pagina": "https://www.f0rbet.com/pronosticos#/sport/66",
     "paginas_extra": ["https://www.f0rbet.com/pronosticos#/sport/67", "https://www.f0rbet.com/pronosticos#/sport/68"],
     "nota": "Plataforma Altenar (su página es f0rbet.com, con cero). Otros deportes: SIN PROBAR."},
    {"casa": "1xBet Ecuador", "tipo": "navegador", "activa": True, "pagina": "https://1xbet.ec/es/line/football",
     "ir_a_deportes": False,
     "paginas_extra": ["https://1xbet.ec/es/line/basketball", "https://1xbet.ec/es/line/tennis",
                       "https://1xbet.ec/es/line/volleyball", "https://1xbet.ec/es/line/ice-hockey"],
     "nota": "Lista de 1xbet.ec por deporte (aparte de la 1xBet internacional del servidor). Otros deportes: SIN PROBAR."},
    {"casa": "Betano", "tipo": "pendiente", "activa": False,
     "nota": "Bloquea a los programas (Cloudflare); no se intenta saltarlo."},
    {"casa": "Betcris", "tipo": "pendiente", "activa": False,
     "nota": "betcris.com solo muestra cuotas con cuenta iniciada."},
    {"casa": "Stake", "tipo": "pendiente", "activa": False,
     "nota": "Muestra casi todas las ligas plegadas y la hora como «16h»; falta un lector."},
    {"casa": "Novibet", "tipo": "pendiente", "activa": False, "nota": "Dejó de operar en Ecuador el 20/07/2026."},
    {"casa": "Coolbet", "tipo": "pendiente", "activa": False, "nota": "Su página de Ecuador está fuera de servicio."},
    {"casa": "Cuotas copiadas a mano", "tipo": "archivo", "activa": True,
     "nota": "Archivos .csv en la carpeta cuotas_manuales (vea el ejemplo)."},
]

EJEMPLO_CSV = """casa,deporte,local,visita,inicio,mercado,resultado,cuota
CasaEjemplo,Futbol,Equipo Ficticio A,Equipo Ficticio B,31/12/2030 20:00,1X2,1,2.10
CasaEjemplo,Futbol,Equipo Ficticio A,Equipo Ficticio B,31/12/2030 20:00,1X2,X,3.20
CasaEjemplo,Futbol,Equipo Ficticio A,Equipo Ficticio B,31/12/2030 20:00,1X2,2,3.60
CasaEjemplo,Futbol,Equipo Ficticio A,Equipo Ficticio B,31/12/2030 20:00,TOTAL 2.5,MAS,1.90
CasaEjemplo,Futbol,Equipo Ficticio A,Equipo Ficticio B,31/12/2030 20:00,TOTAL 2.5,MENOS,1.95
"""


# ---------------------------------------------------------------- configuración
def archivo_casas() -> Path:
    return rutas.carpeta_datos() / "casas.json"


def carpeta_manual() -> Path:
    d = rutas.carpeta_trabajo() / "cuotas_manuales"
    d.mkdir(parents=True, exist_ok=True)
    ej = d / "LEAME_ejemplo.csv.txt"
    if not ej.exists():
        ej.write_text("Copie este contenido a un archivo .csv (cambie los datos):\n\n" + EJEMPLO_CSV, encoding="utf-8")
    return d


def carpeta_respuestas() -> Path:
    d = rutas.carpeta_trabajo() / "respuestas"
    d.mkdir(parents=True, exist_ok=True)
    return d


def cargar_casas() -> list[dict]:
    """casas.json = {"version": 2, "casas": [...]}. El de la 1.0/1.1 (una lista) se guarda aparte y se cambia."""
    ruta = archivo_casas()
    datos = None
    if ruta.exists():
        try:
            datos = json.loads(ruta.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            datos = None
        if isinstance(datos, list) or (isinstance(datos, dict) and datos.get("version", 0) < VERSION_CASAS):
            ruta.replace(ruta.with_name("casas anterior.json"))
            datos = None
    if not isinstance(datos, dict) or not isinstance(datos.get("casas"), list):
        datos = {"version": VERSION_CASAS, "casas": [dict(c) for c in CASAS_INICIALES]}
        ruta.write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
    return datos["casas"]


# ---------------------------------------------------------------- internet (con cuidado)
_robots: dict[str, urllib.robotparser.RobotFileParser | None] = {}


def permitido(url: str) -> bool:
    """Respeta robots.txt del servidor. Si no tiene robots.txt, se permite."""
    p = urllib.parse.urlsplit(url)
    base = f"{p.scheme}://{p.netloc}"
    if base not in _robots:
        rp = urllib.robotparser.RobotFileParser(base + "/robots.txt")
        try:
            rp.read()
        except (urllib.error.URLError, OSError, ValueError):
            rp = None
        _robots[base] = rp
    rp = _robots[base]
    return True if rp is None else rp.can_fetch(AGENTE, url)


def bajar_json(url: str, referer: str = "", espera: float = 20) -> object:
    if not permitido(url):
        raise PermissionError("el robots.txt de la casa no permite leer esta dirección")
    cab = {"User-Agent": AGENTE, "Accept": "application/json"}
    if referer:
        cab["Referer"] = referer
    with urllib.request.urlopen(urllib.request.Request(url, headers=cab), timeout=espera) as r:
        if r.status != 200:
            raise ConnectionError(f"respondió {r.status}")
        return json.loads(r.read().decode("utf-8", "replace"))


# ---------------------------------------------------------------- Altenar
def url_altenar(casa: dict) -> str:
    q = {"culture": "es-ES", "timezoneOffset": "300", "integration": casa.get("integracion", ""),
         "deviceType": "1", "numFormat": "en-GB", "countryCode": "EC", "eventCount": "0", "sportId": "0"}
    return casa.get("servidor", "").rstrip("/") + "/GetUpcoming?" + urllib.parse.urlencode(q)


def _por_id(lista) -> dict:
    return {x.get("id"): x for x in (lista or []) if isinstance(x, dict)}


def _sentido(nombre: str, local: str, visita: str) -> str:
    n = clave(nombre)
    if n in ("1", clave(local)) or (clave(local) and clave(local) in n):
        return "1"
    if n in ("2", clave(visita)) or (clave(visita) and clave(visita) in n):
        return "2"
    if n in ("X", "EMPATE", "DRAW"):
        return "X"
    return ""


def _mas_menos(nombre: str) -> str:
    n = clave(nombre)
    if n.startswith(("MAS", "OVER", "SOBRE", "O ")) or n == "O":
        return "MAS"
    if n.startswith(("MENOS", "UNDER", "BAJO", "U ")) or n == "U":
        return "MENOS"
    return ""


def _linea(*textos) -> str:
    import re
    for t in textos:
        m = re.search(r"\d+(?:[.,]\d+)?", str(t or ""))
        if m:
            return m.group(0)
    return ""


def leer_altenar_json(datos: dict, casa: str, vivo: bool = False) -> list[Evento]:
    """Convierte la respuesta de Altenar en eventos. Lo que no se reconoce se deja fuera (no se inventa).
    vivo=True también deja los partidos que se están jugando (los usa el grabador para el medio tiempo)."""
    deportes = _por_id(datos.get("sports"))
    ligas = _por_id(datos.get("champs"))
    equipos = _por_id(datos.get("competitors"))
    mercados = _por_id(datos.get("markets"))
    cuotas = _por_id(datos.get("odds"))
    eventos = []
    for e in datos.get("events") or []:
        if not isinstance(e, dict) or (not vivo and (e.get("isLive") or e.get("live"))):
            continue
        comp = [equipos.get(i, {}).get("name", "") for i in e.get("competitorIds") or []]
        if len(comp) >= 2 and all(comp[:2]):
            local, visita = comp[0], comp[1]
        else:
            partes = [p.strip() for p in str(e.get("name", "")).replace(" vs. ", " - ").replace(" vs ", " - ")
                      .split(" - ")]
            if len(partes) != 2:
                continue
            local, visita = partes
        sid = e.get("sportId")
        ev = Evento(casa=casa, deporte=deportes.get(sid, {}).get("name") or ALTENAR_DEPORTES.get(sid, str(sid or "")),
                    local=local, visita=visita, inicio=texto_a_fecha(str(e.get("startDate", ""))),
                    liga=ligas.get(e.get("champId"), {}).get("name", ""))
        for mid in e.get("marketIds") or []:
            m = mercados.get(mid)
            if not m:
                continue
            ids = m.get("oddIds") or m.get("desktopOddIds") or []
            if ids and isinstance(ids[0], list):          # a veces viene en filas
                ids = [i for fila in ids for i in fila]
            os_ = [cuotas[i] for i in ids if i in cuotas]
            nombre = clave(m.get("name", ""))
            tipo = m.get("typeId")
            if tipo == 1 or nombre in ("1X2", "RESULTADO FINAL", "RESULTADO DEL PARTIDO"):
                for o in os_:
                    r = {1: "1", 2: "X", 3: "2"}.get(o.get("typeId")) or _sentido(o.get("name", ""), local, visita)
                    if r:
                        ev.poner("1X2", r, o.get("price"))
            elif len(os_) == 2 and ("GANADOR" in nombre or "WINNER" in nombre or nombre in ("12", "MONEYLINE")):
                for o in os_:
                    r = _sentido(o.get("name", ""), local, visita)
                    if r in ("1", "2"):
                        ev.poner("GANADOR", r, o.get("price"))
            elif len(os_) == 2 and nombre.startswith("TOTAL") and "EQUIPO" not in nombre and "TEAM" not in nombre \
                    and "MITAD" not in nombre and "TIEMPO" not in nombre and "HALF" not in nombre:
                for o in os_:
                    r = _mas_menos(o.get("name", ""))
                    linea = _linea(m.get("sv"), o.get("sv"), o.get("name"))
                    if r and linea and _linea_segura(linea.replace(",", ".")):
                        ev.poner(mercado_total(linea), r, o.get("price"))
        if ev.cuotas:
            eventos.append(ev)
    return eventos


def _fecha_tarjeta(partes: list, ahora: dt.datetime | None = None) -> dt.datetime | None:
    """['17.12', '15:00'] (hora de Ecuador, sin año) -> fecha. Si ya pasó hace días, es del año siguiente."""
    import re
    texto = " ".join(str(p) for p in partes or [])
    m = re.search(r"(\d{1,2})[./](\d{1,2})(?:[./](\d{2,4}))?\D+(\d{1,2}):(\d{2})", texto)
    if not m:
        return None
    dd, mm, aa, hh, mi = m.groups()
    ahora = ahora or dt.datetime.now(ECUADOR)
    anio = int(aa) + (2000 if len(aa) == 2 else 0) if aa else ahora.year
    try:
        f = dt.datetime(anio, int(mm), int(dd), int(hh), int(mi), tzinfo=ECUADOR)
    except ValueError:
        return None
    if not aa and f < ahora - dt.timedelta(days=60):
        f = f.replace(year=anio + 1)
    return f


def leer_tarjetas_json(datos: dict, casa: str, deporte: str = "Fútbol", ahora=None) -> list[Evento]:
    """Cuotas leídas de la pantalla: {"tarjetas": [{"fecha": [...], "equipos": [a, b], "cuotas": [[texto, cuota]]}]}.
    El primer grupo es el resultado (1, Empate, 2 o solo 1 y 2); los «Más de (x)» y «Menos de (x)» son totales."""
    eventos = []
    deporte = datos.get("deporte") or deporte
    for t in datos.get("tarjetas") or []:
        if not isinstance(t, dict):
            continue
        equipos = [str(x).strip() for x in t.get("equipos") or [] if str(x).strip()]
        if len(equipos) != 2:
            continue
        local, visita = equipos
        ev = Evento(casa=casa, deporte=deporte, local=local, visita=visita,
                    inicio=_fecha_tarjeta(t.get("fecha"), ahora), liga=str(t.get("liga", "")))
        cuotas = [(str(c[0] or ""), c[1]) for c in t.get("cuotas") or [] if isinstance(c, list) and len(c) == 2]
        if len(cuotas) >= 3 and clave(cuotas[1][0]) in ("EMPATE", "X", "DRAW") \
                and _sentido(cuotas[0][0], local, visita) == "1" and _sentido(cuotas[2][0], local, visita) == "2":
            for (texto, cuota), r in zip(cuotas[:3], ("1", "X", "2")):
                ev.poner("1X2", r, cuota)
        elif len(cuotas) >= 2 and _sentido(cuotas[0][0], local, visita) == "1" \
                and _sentido(cuotas[1][0], local, visita) == "2" and clave(cuotas[0][0]) != clave(cuotas[1][0]):
            ev.poner("GANADOR", "1", cuotas[0][1])
            ev.poner("GANADOR", "2", cuotas[1][1])
        for texto, cuota in cuotas:
            r = _mas_menos(texto)
            linea = _linea(texto)
            if r and linea and _linea_segura(linea.replace(",", ".")):
                ev.poner(mercado_total(linea), r, cuota)
        if ev.cuotas:
            eventos.append(ev)
    return eventos


def _linea_segura(v) -> bool:
    """Totales enteros (2, 3) o de media (2.5). Los de cuarto (2.25) se dejan fuera: no son arbitraje seguro."""
    try:
        return float(v) * 2 == int(float(v) * 2)
    except (TypeError, ValueError):
        return False


def es_lista_1xbet(datos) -> bool:
    return isinstance(datos, list) and any(isinstance(x, dict) and "opponent1" in x and "eventGroups" in x
                                           for x in datos[:5])


MAX_DEPORTES = 8           # páginas de deporte por casa (además de la principal), para no tardar demasiado
_SPORT = re.compile(r"(#/sport/)(\d+)")


def deportes_altenar(capturas: list) -> list[tuple[int, str]]:
    """Deportes que la página de Altenar mostró en su menú: [(id, nombre)]. Vacío si no se vio un menú."""
    vistos: dict[int, str] = {}
    for c in capturas or []:
        try:
            datos = json.loads(c.get("body", "")) if isinstance(c.get("body"), str) else c.get("body")
        except ValueError:
            continue
        pendientes = [datos]
        while pendientes:
            x = pendientes.pop()
            if isinstance(x, dict):
                lista = x.get("sports")
                if isinstance(lista, list) and len(lista) >= 2:
                    for d in lista:
                        if isinstance(d, dict) and isinstance(d.get("id"), int) and d.get("name"):
                            vistos.setdefault(d["id"], str(d["name"]))
                pendientes += [v for v in x.values() if isinstance(v, (dict, list))]
            elif isinstance(x, list):
                pendientes += [v for v in x[:200] if isinstance(v, (dict, list))]
    return sorted(vistos.items())


def paginas_extra(casa: dict, capturas: list | None = None) -> list[str]:
    """Las otras páginas de deporte de una casa: las de casas.json y, en Altenar (#/sport/66), las del menú."""
    extra = [u for u in casa.get("paginas_extra") or [] if isinstance(u, str) and u.startswith("https://")]
    pagina = casa.get("pagina", "")
    if _SPORT.search(pagina):
        for sid, _ in deportes_altenar(capturas or []):
            u = _SPORT.sub(lambda m: m.group(1) + str(sid), pagina)
            if u != pagina and u not in extra:
                extra.append(u)
    return extra[:MAX_DEPORTES]


def sin_repetidos(eventos: list[Evento]) -> list[Evento]:
    """La misma casa puede traer el mismo partido en dos páginas: se deja uno (con todas sus cuotas)."""
    unicos: dict[tuple, Evento] = {}
    for e in eventos:
        k = (e.casa, clave(e.local), clave(e.visita), e.inicio)
        if k in unicos:
            for mercado, rs in e.cuotas.items():
                for r, c in rs.items():
                    unicos[k].cuotas.setdefault(mercado, {}).setdefault(r, c)
        else:
            unicos[k] = e
    return list(unicos.values())


def leer_1xbet_json(datos: list, casa: str) -> list[Evento]:
    """Lista de partidos de 1xBet: grupo 1 = resultado (tipos 1, 2 empate, 3), grupo 17 = total (9 más, 10 menos)."""
    eventos = []
    for g in datos or []:
        if not isinstance(g, dict):
            continue
        o1, o2 = g.get("opponent1") or {}, g.get("opponent2") or {}
        local, visita = str(o1.get("fullName") or "").strip(), str(o2.get("fullName") or "").strip()
        if not local or not visita or g.get("kind") not in (None, 1, 3):
            continue
        try:
            inicio = dt.datetime.fromtimestamp(int(g.get("startTs")), dt.timezone.utc).astimezone(ECUADOR)
        except (TypeError, ValueError, OverflowError, OSError):
            inicio = None
        ev = Evento(casa=casa, deporte=(g.get("sport") or {}).get("name", ""), local=local, visita=visita,
                    inicio=inicio, liga=(g.get("liga") or {}).get("name", ""))
        grupos = list(g.get("eventGroups") or []) + list(g.get("centralBlockEventGroups") or [])
        for gr in grupos:
            if not isinstance(gr, dict):
                continue
            cuotas = [c for fila in gr.get("events") or [] for c in (fila if isinstance(fila, list) else [fila])
                      if isinstance(c, dict)]
            if gr.get("groupId") == 1:
                tipos = {c.get("type"): c.get("cf") for c in cuotas}
                if 2 in tipos:
                    for t, r in ((1, "1"), (2, "X"), (3, "2")):
                        if t in tipos:
                            ev.poner("1X2", r, tipos[t])
                elif 1 in tipos and 3 in tipos:
                    ev.poner("GANADOR", "1", tipos[1])
                    ev.poner("GANADOR", "2", tipos[3])
            elif gr.get("groupId") == 17:
                for c in cuotas:
                    r = {9: "MAS", 10: "MENOS"}.get(c.get("type"))
                    if r and _linea_segura(c.get("parameter")):
                        ev.poner(mercado_total(c.get("parameter")), r, c.get("cf"))
        if ev.cuotas:
            eventos.append(ev)
    return eventos


def leer_altenar(casa: dict) -> list[Evento]:
    url = url_altenar(casa)
    datos = bajar_json(url, referer=casa.get("pagina", ""))
    nombre = rutas.nombre_archivo_seguro(casa["casa"])
    (carpeta_respuestas() / f"{nombre}.json").write_text(json.dumps(datos, ensure_ascii=False), encoding="utf-8")
    if not isinstance(datos, dict):
        raise ValueError("la respuesta no tiene la forma esperada")
    return leer_altenar_json(datos, casa["casa"])


# ---------------------------------------------------------------- cuotas copiadas a mano (CSV)
def leer_csv(ruta: Path) -> list[Evento]:
    eventos: dict[tuple, Evento] = {}
    with open(ruta, encoding="utf-8-sig", newline="") as f:
        muestra = f.read(2048)
        f.seek(0)
        sep = ";" if muestra.count(";") > muestra.count(",") else ","
        for fila in csv.DictReader(f, delimiter=sep):
            fila = {clave(k).lower(): (v or "").strip() for k, v in fila.items() if k}
            if not all(fila.get(k) for k in ("casa", "local", "visita", "mercado", "resultado", "cuota")):
                continue
            k = (fila["casa"], fila["local"], fila["visita"], fila.get("inicio", ""))
            ev = eventos.get(k)
            if ev is None:
                ev = eventos[k] = Evento(fila["casa"], fila.get("deporte", ""), fila["local"], fila["visita"],
                                         texto_a_fecha(fila.get("inicio", "")))
            mercado = clave(fila["mercado"])
            if mercado.startswith("TOTAL"):
                linea = _linea(fila["mercado"])
                if not linea:
                    continue
                mercado = mercado_total(linea)
            resultado = clave(fila["resultado"])
            resultado = {"MÁS": "MAS", "OVER": "MAS", "UNDER": "MENOS", "EMPATE": "X"}.get(resultado, resultado)
            ev.poner(mercado, resultado, fila["cuota"])
    return list(eventos.values())


def leer_carpeta_manual(carpeta: Path | None = None) -> list[Evento]:
    carpeta = carpeta or carpeta_manual()
    eventos = []
    for ruta in sorted(carpeta.glob("*.csv")):
        eventos += leer_csv(ruta)
    return eventos


# ---------------------------------------------------------------- todas las casas
_memoria: dict[str, tuple[float, list[Evento], dict]] = {}   # casa -> (cuándo, eventos, estado)


def recordar(casa: str, eventos: list[Evento], estado: dict) -> None:
    _memoria[casa] = (time.monotonic(), eventos, estado)


def de_memoria(casa: str) -> tuple[list[Evento], dict] | None:
    """Si la casa se leyó hace menos de ESPERA_MINIMA segundos, se usa lo mismo (para no cargarla)."""
    m = _memoria.get(casa)
    if not m or time.monotonic() - m[0] >= ESPERA_MINIMA:
        return None
    hace = int(time.monotonic() - m[0])
    est = dict(m[2])
    est["detalle"] = (f"Lectura de hace {hace} s (se vuelve a leer pasado 1 minuto). " + est.get("detalle", "")).strip()
    return m[1], est


def eventos_de_capturas(capturas: list, casa: str, vivo: bool = False) -> tuple[list[Evento], int]:
    """Lo que cargó la página de la casa -> eventos. Devuelve (eventos, respuestas que se entendieron).
    Primero el lector propio (Altenar); si no entiende nada, el lector general (marcado para revisar)."""
    from . import lector_general as lg
    eventos, entendidas, todos = [], 0, []
    for c in capturas or []:
        if lg.es_rastreador(c.get("url", "")):
            continue
        for datos in lg.textos_json(c.get("body", "")):
            todos.append(datos)
            if isinstance(datos, dict) and isinstance(datos.get("tarjetas"), list):
                evs = leer_tarjetas_json(datos, casa)
                if evs:
                    entendidas += 1
                    eventos += evs
            elif es_lista_1xbet(datos):
                evs = leer_1xbet_json(datos, casa)
                if evs:
                    entendidas += 1
                    eventos += evs
            elif isinstance(datos, dict) and isinstance(datos.get("events"), list) and "odds" in datos:
                evs = leer_altenar_json(datos, casa, vivo)
                if evs:
                    entendidas += 1
                    eventos += evs
    if not eventos:
        for datos in todos:
            evs = lg.leer_json(datos, casa)
            if evs:
                entendidas += 1
                eventos += evs
    # la misma página puede pedir el mismo partido dos veces: se deja el que tiene más cuotas
    unicos: dict[tuple, Evento] = {}
    for e in eventos:
        k = (clave(e.local), clave(e.visita), e.inicio)
        if k not in unicos or sum(map(len, e.cuotas.values())) > sum(map(len, unicos[k].cuotas.values())):
            unicos[k] = e
    return list(unicos.values()), entendidas


def leer_todas(t, casas: list[dict]) -> tuple[list[Evento], list[dict]]:
    """Lee cada casa activa que NO necesita navegador. Si una falla o bloquea, se anota y se sigue."""
    eventos: list[Evento] = []
    estado: list[dict] = []
    for i, c in enumerate(casas, start=1):
        if t is not None:
            if t.parar:
                break
            t.avisar(i, len(casas), c.get("casa", ""))
        tipo = c.get("tipo")
        if tipo == "navegador" and c.get("activa"):
            continue                     # estas las abre la ventana (el navegador va en su hilo)
        if not c.get("activa") or tipo == "pendiente":
            estado.append({"casa": c.get("casa", ""), "estado": "Sin lector", "detalle": c.get("nota", "")})
            continue
        if tipo == "altenar":
            m = de_memoria(c["casa"])
            if m:
                eventos += m[0]
                estado.append(m[1])
                continue
        try:
            if tipo == "altenar":
                evs = leer_altenar(c)
                time.sleep(PAUSA_ENTRE_CASAS)
            elif tipo == "archivo":
                evs = leer_carpeta_manual()
            else:
                raise ValueError(f"tipo de lector desconocido: {tipo}")
            eventos += evs
            est = {"casa": c["casa"], "estado": "Leída" if evs else "Sin partidos", "eventos": len(evs),
                   "detalle": "" if evs else c.get("nota", "")}
            estado.append(est)
            if tipo == "altenar":
                recordar(c["casa"], evs, est)
        except urllib.error.HTTPError as e:
            motivo = "bloqueó la lectura" if e.code in (401, 403, 429) else f"respondió {e.code}"
            estado.append({"casa": c["casa"], "estado": "No se pudo", "detalle": f"La casa {motivo}. "
                           "No se intenta saltar el bloqueo."})
        except Exception as e:  # noqa: BLE001  una casa que falla no detiene a las demás
            estado.append({"casa": c.get("casa", ""), "estado": "No se pudo", "detalle": str(e)[:200]})
    return eventos, estado
